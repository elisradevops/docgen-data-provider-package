import { TFSServices } from '../helpers/tfs';
import { Workitem, QueryTree } from '../models/tfs-data';
import { Helper, Links, Trace, Relations } from '../helpers/helper';
import { Query } from '../models/tfs-data';
import { QueryType } from '../models/tfs-data';
import { QueryAllTypes } from '../models/tfs-data';
import { Column } from '../models/tfs-data';
import { value } from '../models/tfs-data';
import { TestSteps } from '../models/tfs-data';
import TestStepParserHelper from '../utils/testStepParserHelper';

import logger from '../utils/logger';
import { describeError, logCaughtError } from '../helpers/requestContext';
const pLimit = require('p-limit');

type FallbackFetchOutcome = {
  result: any;
  usedFolder: any;
};

type DocTypeBranchConfig = {
  id: string;
  label: string;
  // Candidate folder names (case-insensitive). If none resolve, fallback starts from `fallbackStart`.
  folderNames?: string[];
  fetcher: (folder: any) => Promise<any>;
  // Optional validator to determine whether the fetch produced any usable queries.
  validator?: (result: any) => boolean;
  // Optional explicit starting folder for the fallback chain.
  fallbackStart?: any;
};

type HistoricalQueryListItem = {
  id: string;
  queryName: string;
  path: string;
};

type HistoricalWorkItemSnapshot = {
  id: number;
  workItemType: string;
  title: string;
  state: string;
  areaPath: string;
  iterationPath: string;
  versionId: number | null;
  versionTimestamp: string;
  description: string;
  steps: string;
  testPhase: string;
  relatedLinkCount: number;
  workItemUrl: string;
};

type HistoricalSnapshotResult = {
  queryId: string;
  queryName: string;
  asOf: string;
  total: number;
  rows: HistoricalWorkItemSnapshot[];
  snapshotMap: Map<number, HistoricalWorkItemSnapshot>;
  skippedWorkItemIds: number[];
};

const HISTORICAL_WIT_API_VERSIONS: Array<string | null> = ['7.1', '5.1', null];
const HISTORICAL_BATCH_MAX_IDS = 200;
const HISTORICAL_REQUIRED_WORK_ITEM_FIELDS = [
  'System.Id',
  'System.WorkItemType',
  'System.Title',
  'System.State',
  'System.AreaPath',
  'System.IterationPath',
  'System.Rev',
  'System.ChangedDate',
  'System.Description',
  'Microsoft.VSTS.TCM.Steps',
];
// Process-template-specific: not every project defines either of these.
// workitemsbatch's `fields` filter validates every requested reference name
// against the project's schema and throws TF51535 ("Cannot find field ...")
// if one is missing — unlike an unfiltered per-item GET, which just omits an
// unknown field from the response. toHistoricalWorkItemSnapshot already
// reads TestPhase via a 4-way fallback expecting it might be absent, so it's
// safe to drop these on a TF51535 and retry without them (see
// fetchHistoricalWorkItemsBatch).
const HISTORICAL_OPTIONAL_WORK_ITEM_FIELDS = ['Elisra.TestPhase', 'Custom.TestPhase'];
const HISTORICAL_WORK_ITEM_FIELDS = [
  ...HISTORICAL_REQUIRED_WORK_ITEM_FIELDS,
  ...HISTORICAL_OPTIONAL_WORK_ITEM_FIELDS,
];

/** Default fields fetched per work item in tree/flat query parsing. */
const WI_DEFAULT_FIELDS =
  'System.Description,System.Title,System.WorkItemType,Microsoft.VSTS.TCM.ReproSteps,Microsoft.VSTS.CMMI.Symptom';

export default class TicketsDataProvider {
  orgUrl: string = '';
  token: string = '';
  queriesList: Array<any> = new Array<any>();
  private limit = pLimit(10);
  // Resolved once per project via resolveHistoricalTestPhaseField, so a
  // compare's baseline and compareTo snapshots (and repeated queries against
  // the same provider instance) only pay the discovery call once. Value is
  // the real reference name, or null if the project defines no such field.
  private historicalTestPhaseFieldByProject = new Map<string, Promise<string | null>>();

  constructor(orgUrl: string, token: string) {
    this.orgUrl = orgUrl;
    this.token = token;
  }

  /**
   * Extracts the Azure DevOps project name from a WIQL URL.
   *
   * @param wiqlHref - Full WIQL href (may or may not start with orgUrl)
   * @returns The project name if present; otherwise null
   */
  private getProjectFromWiqlHref(wiqlHref: string): string | null {
    if (!wiqlHref) return null;
    const href = wiqlHref.startsWith(this.orgUrl) ? wiqlHref.substring(this.orgUrl.length) : wiqlHref;
    const beforeApis = href.split('/_apis')[0] || '';
    const segs = beforeApis.split('/').filter(Boolean);
    return segs[0] || null;
  }

  /**
   * Retrieves reference names of fields on the Requirement work item type whose display name
   * indicates a "requirement type" field, ordered by priority.
   * Priority: Microsoft.VSTS.CMMI.RequirementType first (when present), then other matches
   * in the order returned by the API. Falls back to the known ref when no matches are found.
   *
   * @param project - Azure DevOps project name
   * @returns Ordered list of candidate reference names to inspect on each work item
   */
  private async getRequirementTypeFieldRefs(project: string): Promise<string[]> {
    const result: string[] = [];
    try {
      const fieldsUrl = `${this.orgUrl}${project}/_apis/wit/workitemtypes/Requirement/fields`;
      const fieldsResp = await TFSServices.getItemContent(fieldsUrl, this.token);
      const fieldsArr = Array.isArray(fieldsResp?.value) ? fieldsResp.value : [];
      const candidates = fieldsArr
        .filter((f: any) => {
          const nm = String(f?.name || '')
            .toLowerCase()
            .replace(/_/g, ' ');
          return nm.includes('requirement type');
        })
        .map((f: any) => f?.referenceName)
        .filter((x: any) => typeof x === 'string' && x.length > 0);

      const knownRef = 'Microsoft.VSTS.CMMI.RequirementType';
      const unique = new Set<string>();
      if (candidates.includes(knownRef)) {
        result.push(knownRef);
        unique.add(knownRef);
      }
      for (const c of candidates) {
        if (!unique.has(c)) {
          unique.add(c);
          result.push(c);
        }
      }
    } catch (e) {}
    if (result.length === 0) {
      result.push('Microsoft.VSTS.CMMI.RequirementType');
    }
    return result;
  }

  async FetchImageAsBase64(url: string): Promise<string> {
    let image = await TFSServices.fetchAzureDevOpsImageAsBase64(url, this.token, 'get', null);
    return image;
  }

  async GetWorkItem(project: string, id: string): Promise<any> {
    let url = `${this.orgUrl}${project}/_apis/wit/workitems/${id}?$expand=All`;
    return TFSServices.getItemContent(url, this.token);
  }

  async GetWorkItemByUrl(url: string): Promise<any> {
    return TFSServices.getItemContent(url, this.token);
  }

  async GetLinksByIds(project: string, ids: any) {
    var trace: Array<Trace> = new Array<Trace>();
    let wis = await this.PopulateWorkItemsByIds(ids, project);
    let linksMap: any = await this.GetRelationsIds(wis);

    let relations;
    for (let i = 0; i < wis.length; i++) {
      let traceItem: Trace; //= new Trace();
      traceItem = await this.GetParentLink(project, wis[i]);

      if (linksMap.get(wis[i].id)?.rels.length > 0) {
        relations = await this.PopulateWorkItemsByIds(linksMap.get(wis[i].id).rels, project);
        traceItem.links = await this.GetLinks(project, wis[i], relations);
      }
      trace.push(traceItem);
    }
    return trace;
  }

  async GetParentLink(project: string, wi: any) {
    let trace: Trace = new Trace();
    if (wi != null) {
      trace.id = wi.id;
      trace.title = wi.fields['System.Title'];
      trace.url = this.orgUrl + project + '/_workitems/edit/' + wi.id;
      if (wi.fields['System.CustomerId'] != null && wi.fields['System.CustomerId'] != undefined) {
        trace.customerId = wi.fields['System.CustomerId'];
      }
    }
    return trace;
  }
  async GetRelationsIds(ids: any) {
    let rel = new Map<string, Relations>();
    try {
      for (let i = 0; i < ids.length; i++) {
        var link = new Relations();
        link.id = ids[i].id;
        if (ids[i].relations != null)
          for (let j = 0; j < ids[i].relations.length; j++) {
            if (ids[i].relations[j].rel != 'AttachedFile') {
              let index = ids[i].relations[j].url.lastIndexOf('/');
              let id = ids[i].relations[j].url.substring(index + 1);
              link.rels.push(id);
            }
          }
        rel.set(ids[i].id, link);
      }
    } catch (e) {}
    return rel;
  }
  async GetLinks(project: string, wi: any, links: any) {
    var linkList: Array<Links> = new Array<Links>();
    for (let i = 0; i < wi.relations.length; i++) {
      for (let j = 0; j < links.length; j++) {
        let index = wi.relations[i].url.lastIndexOf('/');
        let linkId = wi.relations[i].url.substring(index + 1);
        if (linkId == links[j].id) {
          var link = new Links();
          link.type = wi.relations[i].rel;
          link.id = links[j].id;
          link.title = links[j].fields['System.Title'];
          link.description = links[j].fields['System.Description'];
          link.url = this.orgUrl + project + '/_workitems/edit/' + linkId;
          linkList.push(link);
          break;
        }
      }
    }
    return linkList;
  }
  /**
   * Getting shared queries
   * @param project project name
   * @param path query path
   * @param docType document type
   * @returns
   */
  private normalizeSharedQueriesPath(path: string): string {
    const raw = String(path || '').trim();
    if (!raw) return '';
    const normalized = raw.toLowerCase();
    if (normalized === 'shared' || normalized === 'shared queries') return '';
    return raw;
  }

  async GetSharedQueries(project: string, path: string, docType: string = ''): Promise<any> {
    let url;
    try {
      const normalizedPath = this.normalizeSharedQueriesPath(path);
      if (normalizedPath === '')
        url = `${this.orgUrl}${project}/_apis/wit/queries/Shared%20Queries?$depth=2&$expand=all`;
      else url = `${this.orgUrl}${project}/_apis/wit/queries/${normalizedPath}?$depth=2&$expand=all`;
      let queries: any = await TFSServices.getItemContent(url, this.token);
      logger.debug(`doctype: ${docType}`);
      const normalizedDocType = (docType || '').toLowerCase();
      const queriesWithChildren = await this.ensureQueryChildren(queries);

      switch (normalizedDocType) {
        case 'std':
        case 'stp': {
          const rootCandidates = normalizedDocType === 'stp' ? (['stp', 'std'] as const) : (['std'] as const);
          let stdRoot = queriesWithChildren;
          let stdRootFound = false;
          for (const candidate of rootCandidates) {
            const lookup = await this.getDocTypeRoot(queriesWithChildren, candidate);
            if (lookup.found) {
              stdRoot = lookup.root;
              stdRootFound = true;
              break;
            }
          }
          logger.debug(
            `[GetSharedQueries][${normalizedDocType}] using ${
              stdRootFound ? 'dedicated folder' : 'root queries'
            }`,
          );
          // Each branch describes the dedicated folder names, the fetch routine, and how to validate results.
          const stdBranches = await this.fetchDocTypeBranches(queriesWithChildren, stdRoot, [
            {
              id: 'reqToTest',
              label: '[GetSharedQueries][std][req-to-test]',
              folderNames: [
                'requirement - test',
                'requirement to test case',
                'requirement to test',
                'req to test',
              ],
              fetcher: (folder: any) => this.fetchLinkedReqTestQueries(folder, false),
              validator: (result: any) => this.hasAnyQueryTree(result?.reqTestTree),
            },
            {
              id: 'testToReq',
              label: '[GetSharedQueries][std][test-to-req]',
              folderNames: [
                'test - requirement',
                'test to requirement',
                'test case to requirement',
                'test to req',
              ],
              fetcher: (folder: any) => this.fetchLinkedReqTestQueries(folder, true),
              validator: (result: any) => this.hasAnyQueryTree(result?.testReqTree),
            },
            {
              id: 'mom',
              label: '[GetSharedQueries][std][mom]',
              // 'linked mom' / 'mom': legacy folder names, kept so existing ADO projects still resolve
              folderNames: ['related items', 'linked mom', 'mom'],
              fetcher: (folder: any) => this.fetchRelatedItemsQueries(folder),
              validator: (result: any) => this.hasAnyQueryTree(result?.relatedItemsTree),
            },
          ]);

          const reqToTestResult = stdBranches['reqToTest'];
          const testToReqResult = stdBranches['testToReq'];
          const momResult = stdBranches['mom'];

          const reqTestQueries = {
            reqTestTree: reqToTestResult?.result?.reqTestTree ?? null,
            testReqTree: testToReqResult?.result?.testReqTree ?? reqToTestResult?.result?.testReqTree ?? null,
          };

          const relatedItemsQueries = {
            relatedItemsTree: momResult?.result?.relatedItemsTree ?? null,
          };

          // legacy Linked MOM name — keep until every deployment runs the Related Items versions
          const linkedMomQueries = { linkedMomTree: relatedItemsQueries.relatedItemsTree };

          return { reqTestQueries, relatedItemsQueries, linkedMomQueries };
        }
        case 'str': {
          const { root: strRoot, found: strRootFound } = await this.getDocTypeRoot(
            queriesWithChildren,
            'str',
          );
          logger.debug(`[GetSharedQueries][str] using ${strRootFound ? 'dedicated folder' : 'root queries'}`);
          const strBranches = await this.fetchDocTypeBranches(queriesWithChildren, strRoot, [
            {
              id: 'reqToTest',
              label: '[GetSharedQueries][str][req-to-test]',
              folderNames: [
                'requirement - test',
                'requirement to test case',
                'requirement to test',
                'req to test',
              ],
              fetcher: (folder: any) => this.fetchLinkedReqTestQueries(folder, false),
              validator: (result: any) => this.hasAnyQueryTree(result?.reqTestTree),
            },
            {
              id: 'testToReq',
              label: '[GetSharedQueries][str][test-to-req]',
              folderNames: [
                'test - requirement',
                'test to requirement',
                'test case to requirement',
                'test to req',
              ],
              fetcher: (folder: any) => this.fetchLinkedReqTestQueries(folder, true),
              validator: (result: any) => this.hasAnyQueryTree(result?.testReqTree),
            },
            {
              id: 'openPcrToTest',
              label: '[GetSharedQueries][str][open-pcr-to-test]',
              folderNames: ['open pcr to test case', 'open pcr to test', 'open pcr - test', 'open pcr'],
              fetcher: (folder: any) => this.fetchLinkedOpenPcrTestQueries(folder, false),
              validator: (result: any) => this.hasAnyQueryTree(result?.OpenPcrToTestTree),
            },
            {
              id: 'testToOpenPcr',
              label: '[GetSharedQueries][str][test-to-open-pcr]',
              folderNames: ['test case to open pcr', 'test to open pcr', 'test - open pcr', 'open pcr'],
              fetcher: (folder: any) => this.fetchLinkedOpenPcrTestQueries(folder, true),
              validator: (result: any) => this.hasAnyQueryTree(result?.TestToOpenPcrTree),
            },
          ]);

          const strReqToTest = strBranches['reqToTest'];
          const strTestToReq = strBranches['testToReq'];
          const strOpenPcrToTest = strBranches['openPcrToTest'];
          const strTestToOpenPcr = strBranches['testToOpenPcr'];

          const reqTestTrees = {
            reqTestTree: strReqToTest?.result?.reqTestTree ?? null,
            testReqTree: strTestToReq?.result?.testReqTree ?? strReqToTest?.result?.testReqTree ?? null,
          };

          const openPcrTestTrees = {
            OpenPcrToTestTree: strOpenPcrToTest?.result?.OpenPcrToTestTree ?? null,
            TestToOpenPcrTree:
              strTestToOpenPcr?.result?.TestToOpenPcrTree ??
              strOpenPcrToTest?.result?.TestToOpenPcrTree ??
              null,
          };

          return { reqTestTrees, openPcrTestTrees };
        }
        case 'test-reporter': {
          const { root: testReporterRoot, found: testReporterFound } = await this.getDocTypeRoot(
            queriesWithChildren,
            'test-reporter',
          );
          logger.debug(
            `[GetSharedQueries][test-reporter] using ${
              testReporterFound ? 'dedicated folder' : 'root queries'
            }`,
          );
          const testReporterBranches = await this.fetchDocTypeBranches(
            queriesWithChildren,
            testReporterRoot,
            [
              {
                id: 'testReporter',
                label: '[GetSharedQueries][test-reporter]',
                folderNames: ['test reporter', 'test-reporter'],
                fetcher: (folder: any) => this.fetchTestReporterQueries(folder),
                validator: (result: any) => this.hasAnyQueryTree(result?.testAssociatedTree),
              },
            ],
          );
          const testReporterFetch = testReporterBranches['testReporter'];
          return testReporterFetch?.result ?? { testAssociatedTree: null };
        }
        case 'srs':
          return await this.fetchSrsQueries(queriesWithChildren);
        case 'sysrs':
          return await this.fetchSysRsQueries(queriesWithChildren);
        case 'svd': {
          const { root: svdRoot, found } = await this.getDocTypeRoot(queriesWithChildren, 'svd');
          if (!found) {
            logger.debug('[GetSharedQueries][svd] dedicated folder not found, using fallback tree');
          }
          const svdBranches = await this.fetchDocTypeBranches(queriesWithChildren, svdRoot, [
            {
              id: 'systemOverview',
              label: '[GetSharedQueries][svd][system-overview]',
              folderNames: ['system overview'],
              fetcher: async (folder: any) => {
                const { tree1 } = await this.structureAllQueryPath(folder);
                return tree1;
              },
              validator: (result: any) => !!result,
            },
            {
              id: 'knownBugs',
              label: '[GetSharedQueries][svd][known-bugs]',
              folderNames: ['known bugs', 'known bug'],
              fetcher: async (folder: any) => {
                const { tree2 } = await this.structureAllQueryPath(folder);
                return tree2;
              },
              validator: (result: any) => !!result,
            },
          ]);

          const systemOverviewFetch = svdBranches['systemOverview'];
          const knownBugsFetch = svdBranches['knownBugs'];

          return {
            systemOverviewQueryTree: systemOverviewFetch?.result ?? null,
            knownBugsQueryTree: knownBugsFetch?.result ?? null,
          };
        }
        case 'historical-query':
        case 'historical': {
          const { tree1 } = await this.structureAllQueryPath(queriesWithChildren);
          return {
            historicalQueryTree: tree1 ? [tree1] : [],
          };
        }
        default:
          break;
      }
    } catch (err: any) {
      logCaughtError('Error occurred during fetching shared queries:', err);
      throw err;
    }
  }

  /**
   * Fetches the fields of a specific work item type.
   *
   * @param project - The project name.
   * @param itemType - The work item type.
   * @returns An array of objects containing the field name and reference name.
   */

  async GetFieldsByType(project: string, itemType: string) {
    try {
      let url = `${this.orgUrl}${project}/_apis/wit/workitemtypes/${itemType}/fields`;
      const { value: fields } = await TFSServices.getItemContent(url, this.token);
      return (
        fields
          // filter out the fields that are not relevant for the user
          .filter(
            (field: any) =>
              field.name !== 'ID' &&
              field.name !== 'Title' &&
              field.name !== 'Description' &&
              field.name !== 'Work Item Type' &&
              field.name !== 'Steps',
          )
          .map((field: any) => {
            return {
              text: `${field.name} (${itemType})`,
              key: field.referenceName,
            };
          })
      );
    } catch (err: any) {
      logCaughtError('Error occurred during fetching fields by type:', err);
      throw err;
    }
  }

  /**
   * Returns the project's work item type names and the complete set of valid state names.
   * Used to validate SVD work-item filter options before generation so callers receive
   * a descriptive error instead of a silent zero-result document.
   *
   * Types come from GET _apis/wit/workitemtypes (value[].name).
   * States are extracted from the transitions map keys on the same response — each key
   * is a state name — avoiding N extra per-type state calls.
   *
   * @param project - The project name.
   * @returns An object with `types` (work item type names) and `states` (all state names across types).
   */
  async GetWorkItemTypeStates(project: string): Promise<{ types: string[]; states: string[] }> {
    try {
      const url = `${this.orgUrl}${project}/_apis/wit/workitemtypes`;
      const { value: workItemTypes } = await TFSServices.getItemContent(url, this.token);
      const types: string[] = (workItemTypes ?? []).map((t: any) => t?.name).filter(Boolean);
      // transitions is a map whose keys are state names (e.g. { "Active": [...], "Closed": [...] })
      const stateSet = new Set<string>();
      for (const t of workItemTypes ?? []) {
        for (const stateName of Object.keys(t?.transitions ?? {})) {
          if (stateName) stateSet.add(stateName);
        }
      }
      return { types, states: Array.from(stateSet) };
    } catch (err: any) {
      logCaughtError('Error fetching work item type states:', err);
      throw err;
    }
  }

  /**
   * fetches linked queries
   * @param queries fetched queries
   * @param onlyTestReq get only test req
   * @returns ReqTestTree and TestReqTree
   */
  private async fetchLinkedReqTestQueries(queries: any, onlyTestReq: boolean = false) {
    const { tree1: reqTestTree, tree2: testReqTree } = await this.structureFetchedQueries(
      queries,
      onlyTestReq,
      null,
      ['Requirement'],
      ['Test Case'],
    );
    return { reqTestTree, testReqTree };
  }

  /**
   * fetches related items queries
   * @param queries fetched queries
   * @returns relatedItemsTree
   */

  private async fetchRelatedItemsQueries(queries: any) {
    const { tree1: relatedItemsTree } = await this.structureFetchedQueries(
      queries,
      false,
      null,
      ['Test Case'],
      [
        'Task',
        'Bug',
        'Code Review Request',
        'Change Request',
        'Code Review Response',
        'Epic',
        'Feature',
        'User Story',
        'Feedback Request',
        'Feedback Response',
        'Issue',
        'Risk',
        'Review',
        'Test Plan',
        'Test Suite',
      ],
    );
    return { relatedItemsTree };
  }

  private hasAnyQueryTree(result: any): boolean {
    const inspect = (value: any): boolean => {
      if (!value) {
        return false;
      }

      if (Array.isArray(value)) {
        return value.some(inspect);
      }

      if (typeof value === 'object') {
        if (value.isValidQuery || value.wiql || value.queryType) {
          return true;
        }

        if ('roots' in value && Array.isArray(value.roots) && value.roots.length > 0) {
          return true;
        }

        if ('children' in value && Array.isArray(value.children) && value.children.length > 0) {
          return true;
        }

        return Object.values(value).some(inspect);
      }

      return false;
    };

    return inspect(result);
  }

  /**
   * Fetches and structures linked queries related to open PCR (Problem Change Request) tests.
   *
   * This method retrieves and organizes the relationships between "Test Case" and
   * other entities such as "Bug" and "Change Request" into two tree structures.
   *
   * @param queries - The input queries to be processed and structured.
   * @param onlySourceSide - A flag indicating whether to process only the source side of the queries.
   *                          Defaults to `false`.
   * @returns An object containing two tree structures:
   *          - `OpenPcrToTestTree`: The tree representing the relationship from Open PCR to Test Case.
   *          - `TestToOpenPcrTree`: The tree representing the relationship from Test Case to Open PCR.
   */
  private async fetchLinkedOpenPcrTestQueries(queries: any, onlySourceSide: boolean = false) {
    const { tree1: OpenPcrToTestTree, tree2: TestToOpenPcrTree } = await this.structureFetchedQueries(
      queries,
      onlySourceSide,
      null,
      ['Bug', 'Change Request'],
      ['Test Case'],
    );
    return { OpenPcrToTestTree, TestToOpenPcrTree };
  }

  /**
   * fetches test reporter queries
   * @param queries  fetched queries
   * @returns
   */
  private async fetchTestReporterQueries(queries: any) {
    const { tree1: tree1, tree2: testAssociatedTree } = await this.structureFetchedQueries(
      queries,
      true,
      null,
      ['Requirement', 'Bug', 'Change Request'],
      ['Test Case'],
    );
    return { testAssociatedTree };
  }

  /**
   * Fetches System Requirements queries and structures them into a single tree.
   *
   * Behavior:
   * - Includes oneHop queries.
   * - Includes tree queries (includeTreeQueries = true).
   * - Includes flat queries (includeFlatQueries = true) matching Epic/Feature/Requirement types.
   * - Skips folders whose names match any of the provided excludedFolderNames (case-insensitive).
   *
   * @param queries - Root or folder query node to search under.
   * @param excludedFolderNames - Folder names to exclude from traversal.
   * @returns An object containing `systemRequirementsQueryTree`.
   */
  private async fetchSystemRequirementQueries(queries: any, excludedFolderNames: string[] = []) {
    const allowedTypes = ['epic', 'feature', 'requirement', 'change request', 'task'];
    const { tree1: systemRequirementsQueryTree } = await this.structureFetchedQueries(
      queries,
      false,
      null,
      allowedTypes,
      [],
      undefined,
      undefined,
      true, // Enable processing of both tree and direct link queries, including flat queries
      excludedFolderNames,
      true,
    );
    return { systemRequirementsQueryTree };
  }

  /**
   * Fetches flat Customer/System requirement queries for SysRS traceability.
   * OneHop/tree queries are intentionally excluded for this picker.
   */
  private async fetchFlatUpstreamQueries(
    queries: any,
    excludedFolderNames: string[] = [],
    allowedTypes: string[] = ['requirement'],
  ) {
    const { tree1: systemRequirementsQueryTree } = await this.structureFetchedQueries(
      queries,
      false,
      null,
      allowedTypes,
      [],
      undefined,
      undefined,
      false,
      excludedFolderNames,
      true,
      false,
    );
    return { systemRequirementsQueryTree };
  }

  private async fetchCustomerRequirementQueries(queries: any) {
    const systemRequirementsQueryTree = await this.structureCustomerRequirementQueries(queries);
    return { systemRequirementsQueryTree };
  }

  private async structureCustomerRequirementQueries(
    rootQuery: any,
    parentId: any = null,
  ): Promise<any> {
    try {
      if (!rootQuery?.hasChildren) {
        const isExecutableQuery =
          !rootQuery?.isFolder && ['flat', 'tree', 'oneHop'].includes(rootQuery?.queryType);
        return isExecutableQuery ? this.buildQueryNode(rootQuery, parentId) : null;
      }

      if (!rootQuery.children) {
        const queryUrl = `${rootQuery.url}?$depth=2&$expand=all`;
        const currentQuery = await TFSServices.getItemContent(queryUrl, this.token);
        if (!currentQuery) {
          return null;
        }
        return await this.structureCustomerRequirementQueries(currentQuery, currentQuery.id);
      }

      const childResults = await Promise.all(
        rootQuery.children.map((child: any) =>
          this.structureCustomerRequirementQueries(child, rootQuery.id),
        ),
      );
      const children = childResults.filter((child: any) => child !== null);

      return children.length > 0
        ? {
            id: rootQuery.id,
            pId: parentId,
            value: rootQuery.name,
            title: rootQuery.name,
            children,
          }
        : null;
    } catch (err: any) {
      logger.error(
        `Error occurred while constructing the customer query list with query ${JSON.stringify(rootQuery)}`,
        err,
      );
      return null;
    }
  }

  private async fetchSrsQueries(rootQueries: any) {
    const srsFolder = await this.findQueryFolderByName(rootQueries, 'srs');
    if (!srsFolder) {
      const systemRequirementsQueries = await this.fetchSystemRequirementQueries(rootQueries, []);
      const { SystemToSoftwareRequirementsTree, SoftwareToSystemRequirementsTree } =
        await this.fetchLinkedRequirementsTraceQueries(rootQueries);
      return {
        systemRequirementsQueries,
        systemToSoftwareRequirementsQueries: SystemToSoftwareRequirementsTree,
        softwareToSystemRequirementsQueries: SoftwareToSystemRequirementsTree,
      };
    }

    const srsFolderWithChildren = await this.ensureQueryChildren(srsFolder);
    const systemRequirementsQueries = await this.fetchSystemRequirementQueries(srsFolderWithChildren, [
      'System to Software',
      'Software to System',
    ]);

    const systemToSoftwareFolder = await this.findChildFolderByName(
      srsFolderWithChildren,
      'System to Software',
    );
    const softwareToSystemFolder = await this.findChildFolderByName(
      srsFolderWithChildren,
      'Software to System',
    );

    const systemToSoftwareRequirementsQueries =
      await this.fetchRequirementsTraceQueriesForFolder(systemToSoftwareFolder);
    const softwareToSystemRequirementsQueries =
      await this.fetchRequirementsTraceQueriesForFolder(softwareToSystemFolder);

    return {
      systemRequirementsQueries,
      systemToSoftwareRequirementsQueries,
      softwareToSystemRequirementsQueries,
    };
  }

  private async fetchSysRsQueries(rootQueries: any) {
    const { root: sysRsRoot, found: sysRsRootFound } = await this.getDocTypeRoot(rootQueries, 'sysrs');
    logger.debug(`[GetSharedQueries][sysrs] using ${sysRsRootFound ? 'dedicated folder' : 'root queries'}`);

    const systemToSubsystemFolderNames = ['system to subsystem', 'system-to-subsystem', 'system subsystem'];

    const systemRequirementsQueries = await this.fetchSystemRequirementQueries(
      sysRsRoot,
      systemToSubsystemFolderNames,
    );

    const systemToSubsystemFolder = await this.findChildFolderByPossibleNames(
      sysRsRoot,
      systemToSubsystemFolderNames,
    );
    const systemToSubsystemRequirementsQueries =
      await this.fetchRequirementsTraceQueriesForFolder(systemToSubsystemFolder);

    // Customer/System requirements (traceability table) picker: scan the entire
    // dedicated SysRS folder for executable query nodes. The selected query
    // defines the customer-side candidate set, so discovery does not infer
    // "customer" semantics from WIQL. Scope is intentionally limited to the
    // dedicated `sysrs` folder so unrelated queries from the Shared Queries root
    // do not leak into the picker.
    let customerRequirementsQueries: any = null;
    if (sysRsRootFound) {
      customerRequirementsQueries = await this.fetchCustomerRequirementQueries(sysRsRoot);
    } else {
      logger.debug(
        '[GetSharedQueries][sysrs] dedicated sysrs folder not found; skipping customer-requirements picker',
      );
    }

    return {
      systemRequirementsQueries,
      customerRequirementsQueries,
      // Legacy field retained for backward compatibility with callers/tests.
      // The sub-system -> system trace table is out of scope for v0 and no
      // longer sourced from a hardcoded "System to Customer" folder.
      subsystemToSystemRequirementsQueries: null,
      systemToSubsystemRequirementsQueries,
    };
  }

  /**
   * Fetches and structures linked queries related to requirements traceability with area path filtering.
   *
   * This method retrieves and organizes the bidirectional relationships between
   * Epic/Features/Requirements into two tree structures for traceability analysis.
   * - Tree 1: Sources from area path containing "System" → Targets from area path containing "Software"
   * - Tree 2: Sources from area path containing "Software" → Targets from area path containing "System" (reverse)
   *
   * @param queries - The input queries to be processed and structured.
   * @param onlySourceSide - A flag indicating whether to process only the source side of the queries.
   *                          Defaults to `false`.
   * @returns An object containing two tree structures:
   *          - `SystemToSoftwareRequirementsTree`: The tree representing System → Software Requirements traceability.
   *          - `SoftwareToSystemRequirementsTree`: The tree representing Software → System Requirements traceability.
   */
  private async fetchLinkedRequirementsTraceQueries(queries: any, onlySourceSide: boolean = false) {
    const { tree1: SystemToSoftwareRequirementsTree, tree2: SoftwareToSystemRequirementsTree } =
      await this.structureFetchedQueries(
        queries,
        onlySourceSide,
        null,
        ['epic', 'feature', 'requirement', 'change request'],
        ['epic', 'feature', 'requirement', 'change request'],
        'sys', // Source area filter for tree1: System area paths
        'soft', // Target area filter for tree1: Software area paths (tree2 will be reversed automatically)
      );
    return { SystemToSoftwareRequirementsTree, SoftwareToSystemRequirementsTree };
  }

  private async fetchRequirementsTraceQueriesForFolder(folder: any) {
    if (!folder) {
      return null;
    }

    const { tree1 } = await this.structureFetchedQueries(
      folder,
      false,
      null,
      ['epic', 'feature', 'requirement', 'change request'],
      ['epic', 'feature', 'requirement', 'change request'],
      undefined,
      undefined,
      true,
    );
    return tree1;
  }

  private async findQueryFolderByName(rootQuery: any, folderName: string): Promise<any | null> {
    if (!rootQuery || !folderName) {
      return null;
    }

    const normalizedName = folderName.toLowerCase();
    const queue: any[] = [rootQuery];

    while (queue.length > 0) {
      const current = queue.shift();
      if (!current) {
        continue;
      }

      if (current.isFolder && (current.name || '').toLowerCase() === normalizedName) {
        return current;
      }

      if (current.hasChildren) {
        const currentWithChildren = await this.ensureQueryChildren(current);
        if (currentWithChildren?.children?.length) {
          queue.push(...currentWithChildren.children);
        }
      }
    }

    return null;
  }

  private async findChildFolderByName(parent: any, childName: string): Promise<any | null> {
    if (!parent || !childName) {
      return null;
    }

    const parentWithChildren = await this.ensureQueryChildren(parent);
    if (!parentWithChildren?.children?.length) {
      return null;
    }

    const normalizedName = childName.toLowerCase();
    return (
      parentWithChildren.children.find(
        (child: any) => child.isFolder && (child.name || '').toLowerCase() === normalizedName,
      ) || null
    );
  }

  /**
   * Performs a breadth-first walk starting at `parent` to locate the nearest folder whose
   * name matches any of the provided candidates (case-insensitive). Exact matches win; if none
   * are found the first partial match encountered is returned. When no candidates are located,
   * the method yields `null`.
   */
  private async findChildFolderByPossibleNames(parent: any, possibleNames: string[]): Promise<any | null> {
    if (!parent || !possibleNames?.length) {
      return null;
    }

    const normalizedNames = possibleNames.map((name) => name.toLowerCase());

    const isMatch = (candidate: string, value: string) => value === candidate;
    const isPartialMatch = (candidate: string, value: string) => value.includes(candidate);

    const tryMatch = (folder: any, matcher: (candidate: string, value: string) => boolean) => {
      const folderName = (folder?.name || '').toLowerCase();
      return normalizedNames.some((candidate) => matcher(candidate, folderName));
    };

    const parentWithChildren = await this.ensureQueryChildren(parent);
    if (!parentWithChildren?.children?.length) {
      return null;
    }

    const queue: any[] = [];
    const visited = new Set<string>();
    let partialCandidate: any = null;

    // Seed the queue with direct children so we prefer closer matches before walking deeper.
    for (const child of parentWithChildren.children) {
      if (!child?.isFolder) {
        continue;
      }
      const childId = child.id ?? `${child.name}-${Math.random()}`;
      queue.push(child);
      visited.add(childId);
    }

    const considerFolder = async (folder: any): Promise<any | null> => {
      if (tryMatch(folder, isMatch)) {
        return await this.ensureQueryChildren(folder);
      }

      if (!partialCandidate && tryMatch(folder, isPartialMatch)) {
        partialCandidate = await this.ensureQueryChildren(folder);
      }

      return null;
    };

    for (const child of queue) {
      const match = await considerFolder(child);
      if (match) {
        return match;
      }
    }

    while (queue.length > 0) {
      const current = queue.shift();
      if (!current) {
        continue;
      }

      const currentWithChildren = await this.ensureQueryChildren(current);
      if (!currentWithChildren) {
        continue;
      }

      const match = await considerFolder(currentWithChildren);
      if (match) {
        return match;
      }

      // Breadth-first expansion so we climb the hierarchy gradually.
      if (currentWithChildren.children?.length) {
        for (const child of currentWithChildren.children) {
          if (!child?.isFolder) {
            continue;
          }
          const childId = child.id ?? `${child.name}-${Math.random()}`;
          if (!visited.has(childId)) {
            visited.add(childId);
            queue.push(child);
          }
        }
      }
    }

    return partialCandidate;
  }

  /**
   * Executes `fetcher` against `startingFolder` and, if the validator deems the result empty,
   * climbs ancestor folders toward `rootQueries` until a satisfactory result is produced.
   * The first successful folder short-circuits the search; otherwise the final attempt is
   * returned to preserve legacy behavior.
   */
  private async fetchWithAncestorFallback(
    rootQueries: any,
    startingFolder: any,
    fetcher: (folder: any) => Promise<any>,
    logContext: string,
    validator?: (result: any) => boolean,
  ): Promise<{ result: any; usedFolder: any }> {
    const rootWithChildren = await this.ensureQueryChildren(rootQueries);
    const candidates = await this.buildFallbackChain(rootWithChildren, startingFolder);
    const evaluate = validator ?? ((res: any) => this.hasAnyQueryTree(res));

    let lastResult: any = null;
    let lastFolder: any = startingFolder ?? rootWithChildren;

    for (const candidate of candidates) {
      const enrichedCandidate = await this.ensureQueryChildren(candidate);
      const candidateName = enrichedCandidate?.name ?? '<root>';
      logger.debug(`${logContext} trying folder: ${candidateName}`);
      lastResult = await fetcher(enrichedCandidate);
      lastFolder = enrichedCandidate;
      if (evaluate(lastResult)) {
        logger.debug(`${logContext} using folder: ${candidateName}`);
        return { result: lastResult, usedFolder: enrichedCandidate };
      }
      logger.debug(`${logContext} folder ${candidateName} produced no results, ascending`);
    }

    logger.debug(`${logContext} no folders yielded results, returning last attempt`);
    return { result: lastResult, usedFolder: lastFolder };
  }

  /**
   * Applies `fetchWithAncestorFallback` to each configured branch, resolving dedicated folders
   * when available and emitting a map keyed by branch id. Each outcome includes both the
   * resulting payload and the specific folder that satisfied the fallback chain.
   */
  private async fetchDocTypeBranches(
    queriesWithChildren: any,
    docRoot: any,
    branches: DocTypeBranchConfig[],
  ): Promise<Record<string, FallbackFetchOutcome>> {
    const results: Record<string, FallbackFetchOutcome> = {};
    const effectiveDocRoot = docRoot ?? queriesWithChildren;

    for (const branch of branches) {
      const fallbackStart = branch.fallbackStart ?? effectiveDocRoot;
      let startingFolder = fallbackStart;
      let startingName = startingFolder?.name ?? '<root>';

      // Attempt to locate a more specific child folder, falling back to the provided root if absent.
      if (branch.folderNames?.length && effectiveDocRoot) {
        const resolvedFolder = await this.findChildFolderByPossibleNames(
          effectiveDocRoot,
          branch.folderNames,
        );
        if (resolvedFolder) {
          startingFolder = resolvedFolder;
          startingName = resolvedFolder?.name ?? '<root>';
        }
      }

      logger.debug(`${branch.label} starting folder: ${startingName}`);

      const fetchOutcome = await this.fetchWithAncestorFallback(
        queriesWithChildren,
        startingFolder,
        branch.fetcher,
        branch.label,
        branch.validator,
      );

      logger.debug(`${branch.label} final folder: ${fetchOutcome.usedFolder?.name ?? '<root>'}`);

      results[branch.id] = fetchOutcome;
    }

    return results;
  }

  /**
   * Constructs an ordered list of folders to probe during fallback. The sequence starts at
   * `startingFolder` (if provided) and walks upward through ancestors to the root query tree,
   * ensuring no folder id appears twice.
   */
  private async buildFallbackChain(rootQueries: any, startingFolder: any): Promise<any[]> {
    const chain: any[] = [];
    const seen = new Set<string>();
    const pushUnique = (node: any) => {
      if (!node) {
        return;
      }
      const id = node.id ?? '__root__';
      if (seen.has(id)) {
        return;
      }
      seen.add(id);
      chain.push(node);
    };

    if (startingFolder?.id) {
      const path = await this.findPathToNode(rootQueries, startingFolder.id);
      if (path) {
        for (let i = path.length - 1; i >= 0; i--) {
          pushUnique(path[i]);
        }
      } else {
        pushUnique(startingFolder);
      }
    } else if (startingFolder) {
      pushUnique(startingFolder);
    }

    pushUnique(rootQueries);
    return chain;
  }

  /**
   * Recursively searches the query tree for the node with the provided id and returns the
   * path (root → target). Nodes are enriched with children on demand and a visited set guards
   * against cycles within malformed data.
   */
  private async findPathToNode(
    currentNode: any,
    targetId: string,
    visited: Set<string> = new Set<string>(),
  ): Promise<any[] | null> {
    if (!currentNode) {
      return null;
    }

    const currentId = currentNode.id ?? '__root__';
    if (visited.has(currentId)) {
      return null;
    }
    visited.add(currentId);

    if (currentNode.id === targetId) {
      return [currentNode];
    }

    const enrichedNode = await this.ensureQueryChildren(currentNode);
    const children = enrichedNode?.children;
    if (!children?.length) {
      return null;
    }

    for (const child of children) {
      const path = await this.findPathToNode(child, targetId, visited);
      if (path) {
        return [enrichedNode, ...path];
      }
    }

    return null;
  }

  private async getDocTypeRoot(
    rootQueries: any,
    docTypeName: string,
  ): Promise<{ root: any; found: boolean }> {
    if (!rootQueries) {
      return { root: rootQueries, found: false };
    }

    const docTypeFolder = await this.findQueryFolderByName(rootQueries, docTypeName);
    if (docTypeFolder) {
      const folderWithChildren = await this.ensureQueryChildren(docTypeFolder);
      return { root: folderWithChildren, found: true };
    }

    return { root: rootQueries, found: false };
  }

  private async ensureQueryChildren(node: any): Promise<any> {
    if (!node || !node.hasChildren || (Array.isArray(node.children) && node.children.length > 0)) {
      return node;
    }

    if (!node.url) {
      return node;
    }

    const queryUrl = `${node.url}?$depth=2&$expand=all`;
    const refreshedNode = await TFSServices.getItemContent(queryUrl, this.token);
    Object.assign(node, refreshedNode);
    return node;
  }

  async GetQueryResultsFromWiql(
    wiqlHref: string = '',
    displayAsTable: boolean = false,
    testCaseToRelatedWiMap: Map<number, Set<any>>,
    fetchAllFields: boolean = false,
  ): Promise<any> {
    try {
      if (!wiqlHref) {
        throw new Error('Incorrect WIQL Link');
      }
      // Remember to add customer id if needed
      const queryResult: QueryTree = await TFSServices.getItemContent(wiqlHref, this.token);
      if (!queryResult) {
        throw new Error('Query result failed');
      }

      switch (queryResult.queryType) {
        case QueryType.OneHop:
          return displayAsTable
            ? await this.parseDirectLinkedQueryResultForTableFormat(queryResult, testCaseToRelatedWiMap)
            : await this.parseTreeQueryResult(queryResult, fetchAllFields);
        case QueryType.Tree:
          return await this.parseTreeQueryResult(queryResult, fetchAllFields);
        case QueryType.Flat:
          return displayAsTable
            ? await this.parseFlatQueryResultForTableFormat(queryResult)
            : await this.parseFlatQueryResult(queryResult, fetchAllFields);
        default:
          break;
      }
    } catch (err: any) {
      logCaughtError(`Could not fetch query results for ${wiqlHref}:`, err);
    }
  }

  private compareFieldValues(a: any, b: any): number {
    const aMissing = a === undefined || a === null || a === '';
    const bMissing = b === undefined || b === null || b === '';
    if (aMissing && bMissing) return 0;
    if (aMissing) return 1; // missing values sort last
    if (bMissing) return -1;
    if (typeof a === 'number' && typeof b === 'number') return a - b;
    return String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: 'base' });
  }

  private compareBySortColumns(a: any, b: any, sortColumns: any[]): number {
    for (const sortColumn of sortColumns) {
      const referenceName = sortColumn?.field?.referenceName;
      if (!referenceName) continue;
      const cmp = this.compareFieldValues(a?.fields?.[referenceName], b?.fields?.[referenceName]);
      if (cmp !== 0) return sortColumn.descending ? -cmp : cmp;
    }
    return 0;
  }

  private async parseDirectLinkedQueryResultForTableFormat(
    queryResult: QueryTree,
    testCaseToRelatedWiMap: Map<number, Set<any>>,
  ) {
    const { columns, workItemRelations, sortColumns } = queryResult;

    if (workItemRelations?.length === 0) {
      throw new Error('No related work items were found');
    }

    const columnsToShowMap: Map<string, string> = new Map();

    const columnSourceMap: Map<string, string> = new Map();
    const columnTargetsMap: Map<string, string> = new Map();

    //The map is copied because there are different fields for each WI type,
    //Need to consider both ways (Req->Test; Test->Req)
    columns.forEach((column: any) => {
      const { referenceName, name } = column;
      if (name === 'CustomerRequirementId') {
        columnsToShowMap.set(referenceName, 'Customer ID');
      } else {
        columnsToShowMap.set(referenceName, name);
      }
    });

    // Initialize maps
    const sourceTargetsMap: Map<any, any[]> = new Map();
    const lookupMap: Map<number, any> = new Map();

    if (workItemRelations) {
      // Step 1: Collect all unique work item IDs that need to be fetched
      const sourceIds = new Set<number>();
      const targetIds = new Set<number>();

      for (const relation of workItemRelations) {
        if (!relation.source) {
          // Root link - target is actually the source
          sourceIds.add(relation.target.id);
        } else {
          sourceIds.add(relation.source.id);
          if (relation.target) {
            targetIds.add(relation.target.id);
          }
        }
      }

      // Step 2: Fetch all work items in parallel with concurrency limit
      const allSourcePromises = Array.from(sourceIds).map((id) =>
        this.limit(() => {
          const relation = workItemRelations.find(
            (r) => (!r.source && r.target.id === id) || r.source?.id === id,
          );
          return this.fetchWIForQueryResult(relation, columnsToShowMap, columnSourceMap, true);
        }),
      );

      const allTargetPromises = Array.from(targetIds).map((id) =>
        this.limit(() => {
          const relation = workItemRelations.find((r) => r.target?.id === id);
          return this.fetchWIForQueryResult(relation, columnsToShowMap, columnTargetsMap, true);
        }),
      );

      // Wait for all fetches to complete in parallel (with concurrency control)
      const [sourceWorkItems, targetWorkItems] = await Promise.all([
        Promise.all(allSourcePromises),
        Promise.all(allTargetPromises),
      ]);

      // Build lookup maps
      const sourceWorkItemMap = new Map<number, any>();
      sourceWorkItems.forEach((wi) => {
        sourceWorkItemMap.set(wi.id, wi);
        if (!lookupMap.has(wi.id)) {
          lookupMap.set(wi.id, wi);
        }
      });

      const targetWorkItemMap = new Map<number, any>();
      targetWorkItems.forEach((wi) => {
        targetWorkItemMap.set(wi.id, wi);
        if (!lookupMap.has(wi.id)) {
          lookupMap.set(wi.id, wi);
        }
      });

      // Step 3: Build the sourceTargetsMap using the fetched work items
      for (const relation of workItemRelations) {
        if (!relation.source) {
          // Root link
          const wi = sourceWorkItemMap.get(relation.target.id);
          if (wi && !sourceTargetsMap.has(wi)) {
            sourceTargetsMap.set(wi, []);
          }
          continue;
        }

        if (!relation.target) {
          throw new Error('Target relation is missing');
        }

        const sourceWorkItem = sourceWorkItemMap.get(relation.source.id);
        if (!sourceWorkItem) {
          throw new Error('Source relation has no mapping');
        }

        const targetWi = targetWorkItemMap.get(relation.target.id);
        if (!targetWi) {
          throw new Error('Target work item not found');
        }

        // In case if source is a test case
        this.mapTestCaseToRelatedItem(sourceWorkItem, targetWi, testCaseToRelatedWiMap);

        // In case of target is a test case
        this.mapTestCaseToRelatedItem(targetWi, sourceWorkItem, testCaseToRelatedWiMap);

        const targets: any = sourceTargetsMap.get(sourceWorkItem) || [];
        targets.push(targetWi);
        sourceTargetsMap.set(sourceWorkItem, targets);
      }
    }

    columnsToShowMap.clear();

    // Apply the ADO query's ORDER BY (sortColumns) to the resolved rows — otherwise rows
    // render in relation-fetch order regardless of how the user sorted the query in ADO.
    let orderedSourceTargetsMap = sourceTargetsMap;
    if (sortColumns && sortColumns.length > 0) {
      const sortedEntries = [...sourceTargetsMap.entries()].sort(([sourceA], [sourceB]) =>
        this.compareBySortColumns(sourceA, sourceB, sortColumns),
      );
      orderedSourceTargetsMap = new Map(sortedEntries);
      for (const targets of orderedSourceTargetsMap.values()) {
        targets.sort((targetA, targetB) => this.compareBySortColumns(targetA, targetB, sortColumns));
      }
    }

    return {
      sourceTargetsMap: orderedSourceTargetsMap,
      sortingSourceColumnsMap: columnSourceMap,
      sortingTargetsColumnsMap: columnTargetsMap,
    };
  }

  private mapTestCaseToRelatedItem(
    sourceWi: any,
    targetWi: any,
    testCaseToRelatedItemMap: Map<number, Set<any>>,
  ) {
    if (sourceWi.fields['System.WorkItemType'] == 'Test Case') {
      if (!testCaseToRelatedItemMap.has(sourceWi.id)) {
        testCaseToRelatedItemMap.set(sourceWi.id, new Set());
      }
      const relatedItemsSet = testCaseToRelatedItemMap.get(sourceWi.id);
      if (relatedItemsSet) {
        // Check if there's already an item with the same ID
        const alreadyExists = [...relatedItemsSet].some((reqItem) => reqItem.id === targetWi.id);
        if (!alreadyExists) {
          relatedItemsSet.add(targetWi);
        }
      }
    }
  }

  private async parseFlatQueryResultForTableFormat(queryResult: QueryTree) {
    const { columns, workItems, sortColumns } = queryResult;

    if (workItems?.length === 0) {
      throw new Error('No work items were found');
    }

    const columnsToShowMap: Map<string, string> = new Map();

    const fieldsToIncludeMap: Map<string, string> = new Map();

    //The map is copied because there are different fields for each WI type,
    columns.forEach((column: any) => {
      const { referenceName, name } = column;
      if (name === 'CustomerRequirementId') {
        columnsToShowMap.set(referenceName, 'Customer ID');
      } else {
        columnsToShowMap.set(referenceName, name);
      }
    });

    // Fetch all work items in parallel with concurrency limit
    const wiSet: Set<any> = new Set();
    if (workItems) {
      const fetchPromises = workItems.map((workItem) =>
        this.limit(() => this.fetchWIForQueryResult(workItem, columnsToShowMap, fieldsToIncludeMap, false)),
      );

      const fetchedWorkItems = await Promise.all(fetchPromises);
      fetchedWorkItems.forEach((wi) => wiSet.add(wi));
    }

    columnsToShowMap.clear();

    // Apply the ADO query's ORDER BY (sortColumns) — otherwise rows render in fetch order
    // regardless of how the user sorted the query in ADO.
    let orderedWorkItems = [...wiSet];
    if (sortColumns && sortColumns.length > 0) {
      orderedWorkItems = orderedWorkItems.sort((a, b) => this.compareBySortColumns(a, b, sortColumns));
    }

    return {
      fetchedWorkItems: orderedWorkItems,
      fieldsToIncludeMap,
    };
  }

  private async parseTreeQueryResult(queryResult: QueryTree, fetchAllFields: boolean = false) {
    const { workItemRelations } = queryResult;
    if (!workItemRelations) return null;

    logger.debug(`parseTreeQueryResult: Processing ${workItemRelations.length} workItemRelations`);

    const allItems: Record<number, any> = {};
    const rootOrder: number[] = [];
    const rootSet = new Set<number>(); // track roots for dedupe

    // Initialize ALL nodes from workItemRelations (not just hierarchy ones)
    // This ensures nodes with non-hierarchy links are also available
    for (const rel of workItemRelations) {
      const t = rel.target;
      if (!allItems[t.id]) await this.initTreeQueryResultItem(t, allItems, fetchAllFields);

      // Also initialize source nodes if they exist
      if (rel.source && !allItems[rel.source.id]) {
        await this.initTreeQueryResultItem(rel.source, allItems, fetchAllFields);
      }

      if (rel.rel === null && rel.source === null) {
        if (!rootSet.has(t.id)) {
          rootSet.add(t.id);
          rootOrder.push(t.id);
        }
      }
    }
    logger.debug(
      `parseTreeQueryResult: Found ${rootOrder.length} roots, ${Object.keys(allItems).length} total nodes`,
    );

    // Attach only forward hierarchy edges; dedupe children by id per parent
    let hierarchyCount = 0;
    let skippedNonHierarchy = 0;
    for (const rel of workItemRelations) {
      if (!rel.source) continue;
      const linkType = (rel.rel || '').toLowerCase();
      if (!linkType.includes('hierarchy-forward')) {
        skippedNonHierarchy++;
        continue; // skip reverse/others
      }

      const parentId = rel.source.id;
      const childId = rel.target.id;

      // Nodes should already be initialized, but double-check
      if (!allItems[parentId]) {
        logger.warn(`Parent ${parentId} not found, initializing now`);
        await this.initTreeQueryResultItem(rel.source, allItems, fetchAllFields);
      }
      if (!allItems[childId]) {
        logger.warn(`Child ${childId} not found, initializing now`);
        await this.initTreeQueryResultItem(rel.target, allItems, fetchAllFields);
      }

      const parent = allItems[parentId];
      parent._childrenSet ||= new Set<number>();
      if (!parent._childrenSet.has(childId)) {
        parent._childrenSet.add(childId);
        parent.children.push(allItems[childId]);
        hierarchyCount++;
      }
      // If this child was previously considered a root, remove it from roots
      if (rootSet.has(childId)) {
        rootSet.delete(childId);
      }
    }
    logger.debug(
      `parseTreeQueryResult: ${hierarchyCount} hierarchy links, ${skippedNonHierarchy} non-hierarchy links skipped`,
    );

    // Return roots in original order, excluding those that became children
    const roots = rootOrder.filter((id) => rootSet.has(id)).map((id) => allItems[id]);
    logger.debug(
      `parseTreeQueryResult: Returning ${roots.length} roots with ${Object.keys(allItems).length} total items`,
    );

    // Optional: clean helper sets
    for (const id in allItems) delete allItems[id]._childrenSet;

    return {
      roots, // your parsed tree (what you currently return)
      workItemRelations, // all relations for link-driven rendering
      allItems, // all fetched items (including those not in hierarchy)
    };
  }

  private async initTreeQueryResultItem(item: any, allItems: any, fetchAllFields: boolean = false) {
    const urlWi = fetchAllFields ? `${item.url}` : `${item.url}?fields=${WI_DEFAULT_FIELDS}`;
    const wi = await TFSServices.getItemContent(urlWi, this.token);
    const fields = wi?.fields || {};
    // need to fetch the WI with only the the title, the web URL and the description
    allItems[item.id] = {
      id: item.id,
      title: fields['System.Title'] || '',
      description: fields['Microsoft.VSTS.CMMI.Symptom'] ?? fields['System.Description'] ?? '',
      htmlUrl: wi._links.html.href,
      fields,
      workItemType: fields['System.WorkItemType'] || '',
      children: [],
    };
  }

  private async initFlatQueryResultItem(
    item: any,
    workItemMap: Map<number, any>,
    fetchAllFields: boolean = false,
  ) {
    const urlWi = fetchAllFields ? `${item.url}` : `${item.url}?fields=${WI_DEFAULT_FIELDS}`;
    const wi = await TFSServices.getItemContent(urlWi, this.token);
    const fields = wi?.fields || {};
    // need to fetch the WI with only the the title, the web URL and the description
    workItemMap.set(item.id, {
      id: item.id,
      title: fields['System.Title'] || '',
      description: fields['Microsoft.VSTS.CMMI.Symptom'] ?? fields['System.Description'] ?? '',
      htmlUrl: wi._links.html.href,
      fields,
      workItemType: fields['System.WorkItemType'] || '',
    });
  }

  private async parseFlatQueryResult(queryResult: QueryTree, fetchAllFields: boolean = false) {
    const { workItems } = queryResult;
    if (!workItems) {
      logger.warn(`No work items were found for this requested query`);
      return null;
    }

    try {
      const workItemsResultMap: Map<number, any> = new Map();
      for (const wi of workItems) {
        if (!workItemsResultMap.has(wi.id)) {
          await this.initFlatQueryResultItem(wi, workItemsResultMap, fetchAllFields);
        }
      }
      return [...workItemsResultMap.values()];
    } catch (error: any) {
      logCaughtError('could not parse requested flat query:', error);
    }
  }

  private async fetchWIForQueryResult(
    receivedObject: any,
    columnMap: Map<string, string>,
    resultedRefNameMap: Map<string, string>,
    isRelation: boolean,
  ) {
    const baseUrl = isRelation ? `${receivedObject.target.url}` : `${receivedObject.url}`;
    // Computed/read-only fields (e.g. System.NodeName) are only populated by ADO when explicitly
    // requested via `fields=`; a plain GET omits them even though they're declared query columns.
    const requestedFields = new Set([...columnMap.keys(), 'System.WorkItemType', 'System.Title']);
    const url = `${baseUrl}?fields=${Array.from(requestedFields).join(',')}`;
    const wi: any = await TFSServices.getItemContent(url, this.token);
    if (!wi) {
      throw new Error(`WI ${isRelation ? receivedObject.target.id : receivedObject.id} not found`);
    }

    this.filterFieldsByColumns(wi, columnMap, resultedRefNameMap);
    return wi;
  }

  // get queris structured
  GetModeledQuery(list: Array<any>): Array<any> {
    let queryListObject: Array<any> = [];
    list.forEach((query) => {
      let newObj = {
        queryName: query.name,
        wiql: query._links.wiql != null ? query._links.wiql : null,
        id: query.id,
      };
      queryListObject.push(newObj);
    });
    return queryListObject;
  }
  // gets query results
  async GetQueryResultsByWiqlHref(wiqlHref: string, project: string): Promise<any> {
    try {
      let results: any = await TFSServices.getItemContent(wiqlHref, this.token);
      let modeledResult = await this.GetModeledQueryResults(results, project);
      if (modeledResult.queryType == 'tree') {
        let levelResults: Array<Workitem> = Helper.LevelBuilder(
          modeledResult,
          modeledResult.workItems[0].fields[0].value,
        );
        return levelResults;
      }
      return modeledResult.workItems;
    } catch (e) {
      // Callers get undefined and render an empty section, so the failure must show up in the run's log.
      logCaughtError(`Failed to get query results by WIQL href in project ${project}:`, e);
    }
  }
  // gets query results
  async GetQueryResultsByWiqlString(wiql: string, projectName: string): Promise<any> {
    let res;
    let url = `${this.orgUrl}${projectName}/_apis/wit/wiql?$top=2147483646&expand=all`;
    try {
      res = await TFSServices.getItemContent(url, this.token, 'post', {
        query: wiql,
      });
    } catch (error) {
      logCaughtError(`Failed to run WIQL query in project ${projectName}:`, error);
      return [];
    }
    return res;
  }
  async GetQueryResultById(query: string, project: string): Promise<any> {
    var url = `${this.orgUrl}${project}/_apis/wit/queries/${query}`;
    let querie: any = await TFSServices.getItemContent(url, this.token);
    var wiql = querie._links.wiql;
    return await this.GetQueryResultsByWiqlHref(wiql.href, project);
  }

  async GetQueryDefinitionById(
    queryId: string,
    project: string,
  ): Promise<{ id: string; name: string; columns: any[]; wiql: any }> {
    const url = `${this.orgUrl}${project}/_apis/wit/queries/${encodeURIComponent(queryId)}?$expand=all`;
    const def: any = await TFSServices.getItemContent(url, this.token);
    return {
      id: def?.id ?? queryId,
      name: def?.name ?? '',
      columns: def?.columns ?? [],
      wiql: def?._links?.wiql ?? null,
    };
  }

  private normalizeHistoricalAsOf(value: string): string {
    const raw = String(value || '').trim();
    if (!raw) {
      throw new Error('asOf date-time is required');
    }
    const parsed = new Date(raw);
    if (Number.isNaN(parsed.getTime())) {
      throw new Error(`Invalid date-time value: ${raw}`);
    }
    return parsed.toISOString();
  }

  private normalizeHistoricalCompareValue(value: unknown): string {
    if (value == null) {
      return '';
    }
    if (typeof value === 'string') {
      return value.replace(/\s+/g, ' ').trim();
    }
    if (Array.isArray(value)) {
      return value
        .map((item) => this.normalizeHistoricalCompareValue(item))
        .filter((item) => item !== '')
        .sort((a, b) => a.localeCompare(b))
        .join('; ');
    }
    if (typeof value === 'object') {
      const fallback = value as Record<string, unknown>;
      if (typeof fallback.displayName === 'string') {
        return this.normalizeHistoricalCompareValue(fallback.displayName);
      }
      if (typeof fallback.name === 'string') {
        return this.normalizeHistoricalCompareValue(fallback.name);
      }
      return this.normalizeHistoricalCompareValue(JSON.stringify(value));
    }
    return String(value).trim();
  }

  /**
   * Stores rich-text fields (Description, Steps) with only whitespace trimmed, preserving markup
   * so the report renderer can clean/render it faithfully. Equality between two snapshots must go
   * through canonicalizeHistoricalRichTextForCompare instead of comparing this value directly.
   */
  private rawHistoricalRichText(value: unknown): string {
    if (value == null) {
      return '';
    }
    if (typeof value === 'string') {
      return value.trim();
    }
    return this.normalizeHistoricalCompareValue(value);
  }

  /**
   * Canonicalizes a rich-text field for equality comparison only. Intentionally identical to the
   * whitespace collapse previously applied at storage time, so Changed/No-changes verdicts and
   * summary counts are unaffected by storing the raw value for rendering.
   */
  private canonicalizeHistoricalRichTextForCompare(value: unknown): string {
    return this.normalizeHistoricalCompareValue(value);
  }

  /**
   * Parses baseline/compareTo Steps XML into per-step Action/Expected arrays for a changed test
   * case, so the report can render readable steps instead of raw Steps XML. Best-effort: a parse
   * failure (malformed XML, shared-step lookup error) must not fail the whole comparison, so it
   * logs and falls back to leaving the caller with only the raw XML strings.
   */
  private async parseHistoricalStepsForDiff(
    testStepParserHelper: TestStepParserHelper,
    baselineStepsXml: string,
    compareToStepsXml: string,
  ): Promise<{ baselineSteps: TestSteps[]; compareToSteps: TestSteps[] } | null> {
    try {
      const emptyRevisionMap = new Map<number, number>();
      const [baselineSteps, compareToSteps] = await Promise.all([
        baselineStepsXml
          ? testStepParserHelper.parseTestSteps(baselineStepsXml, emptyRevisionMap)
          : Promise.resolve([]),
        compareToStepsXml
          ? testStepParserHelper.parseTestSteps(compareToStepsXml, emptyRevisionMap)
          : Promise.resolve([]),
      ]);
      return { baselineSteps, compareToSteps };
    } catch (err: any) {
      logger.warn(`Failed to parse historical Steps XML for diff rendering: ${err?.message || err}`);
      return null;
    }
  }

  private normalizeTestPhaseValue(value: unknown): string {
    const rendered = this.normalizeHistoricalCompareValue(value);
    if (!rendered) {
      return '';
    }
    const parts = rendered
      .split(/[;,]/)
      .map((part) => part.trim())
      .filter((part) => part.length > 0);
    if (parts.length <= 1) {
      return rendered;
    }
    const unique = Array.from(new Set(parts));
    unique.sort((a, b) => a.localeCompare(b));
    return unique.join('; ');
  }

  private isTestCaseType(workItemType: string): boolean {
    const normalized = String(workItemType || '')
      .trim()
      .toLowerCase();
    return normalized === 'test case' || normalized === 'testcase';
  }

  private toHistoricalRevision(value: unknown): number | null {
    const n = Number(value);
    if (!Number.isFinite(n)) {
      return null;
    }
    return n;
  }

  private extractHistoricalWorkItemIds(queryResult: any): number[] {
    const ids = new Set<number>();

    const pushId = (candidate: unknown) => {
      const n = Number(candidate);
      if (Number.isFinite(n)) {
        ids.add(n);
      }
    };

    const workItems = Array.isArray(queryResult?.workItems) ? queryResult.workItems : [];
    for (const workItem of workItems) {
      pushId(workItem?.id);
    }

    const workItemRelations = Array.isArray(queryResult?.workItemRelations)
      ? queryResult.workItemRelations
      : [];
    for (const relation of workItemRelations) {
      pushId(relation?.source?.id);
      pushId(relation?.target?.id);
    }

    return Array.from(ids.values()).sort((a, b) => a - b);
  }

  private appendAsOfToWiql(wiql: string, asOfIso: string): string {
    const raw = String(wiql || '').trim();
    if (!raw) {
      return '';
    }
    const withoutAsOf = raw.replace(/\s+ASOF\s+'[^']*'/i, '');
    return `${withoutAsOf} ASOF '${asOfIso}'`;
  }

  private appendApiVersion(url: string, apiVersion: string | null): string {
    if (!apiVersion) {
      return url;
    }
    const separator = url.includes('?') ? '&' : '?';
    return `${url}${separator}api-version=${encodeURIComponent(apiVersion)}`;
  }

  private shouldRetryHistoricalWithLowerVersion(error: any): boolean {
    if (error?._historicalFallbackExhausted) {
      return false;
    }
    const status = Number(error?.response?.status || 0);
    if (status === 401 || status === 403) {
      return false;
    }
    const message = String(error?.response?.data?.message || error?.message || '');
    // TF##### errors are semantic ADO rejections (invalid path, missing field, etc.) —
    // not api-version compatibility issues. Retrying wastes time and amplifies timeouts.
    if (/(^|\s)TF\d{4,6}:/i.test(message)) {
      return false;
    }
    if (status >= 500) {
      return true;
    }
    if ([400, 404, 405, 406, 410].includes(status)) {
      return true;
    }
    return /api[- ]?version/i.test(message);
  }

  private async withHistoricalApiVersionFallback<T>(
    operation: string,
    task: (apiVersion: string | null) => Promise<T>,
  ): Promise<{ apiVersion: string | null; result: T }> {
    let lastError: any = null;
    for (const apiVersion of HISTORICAL_WIT_API_VERSIONS) {
      try {
        const result = await task(apiVersion);
        return { apiVersion, result };
      } catch (error: any) {
        lastError = error;
        const status = Number(error?.response?.status || 0);
        const apiVersionLabel = apiVersion || 'default';
        logger.warn(
          `[${operation}] failed with api-version=${apiVersionLabel}${status ? ` (status ${status})` : ''}`,
        );
        if (
          !this.shouldRetryHistoricalWithLowerVersion(error) ||
          apiVersion === HISTORICAL_WIT_API_VERSIONS[HISTORICAL_WIT_API_VERSIONS.length - 1]
        ) {
          throw error;
        }
      }
    }
    throw lastError || new Error(`[${operation}] Failed to execute historical request`);
  }

  private chunkHistoricalWorkItemIds(ids: number[]): number[][] {
    const chunks: number[][] = [];
    for (let i = 0; i < ids.length; i += HISTORICAL_BATCH_MAX_IDS) {
      chunks.push(ids.slice(i, i + HISTORICAL_BATCH_MAX_IDS));
    }
    return chunks;
  }

  private normalizeHistoricalQueryPath(path: string): string {
    const rawPath = String(path || '').trim();
    const normalizedRoot = rawPath.toLowerCase();
    if (rawPath === '' || normalizedRoot === 'shared' || normalizedRoot === 'shared queries') {
      return 'Shared%20Queries';
    }

    const segments = rawPath
      .replace(/\\/g, '/')
      .split('/')
      .filter((segment) => segment.trim() !== '')
      .map((segment) => {
        try {
          return encodeURIComponent(decodeURIComponent(segment));
        } catch (error) {
          return encodeURIComponent(segment);
        }
      });
    return segments.join('/');
  }

  private normalizeHistoricalQueryRoot(root: any): any {
    if (!root) return root;
    if (Array.isArray(root?.children) || typeof root?.isFolder === 'boolean') {
      return root;
    }
    if (Array.isArray(root?.value)) {
      return {
        id: 'root',
        name: 'Shared Queries',
        isFolder: true,
        children: root.value,
      };
    }
    return root;
  }

  private historicalErrorMessage(error: any): string {
    return String(error?.response?.data?.message || error?.message || error || '').trim();
  }

  private isHistoricalMissingWorkItemError(error: any, workItemId: number): boolean {
    const status = Number(error?.response?.status || error?.status || 0);
    const message = this.historicalErrorMessage(error);
    if (!message) {
      return false;
    }

    const mentionsWorkItem = /\bwork\s*item\b/i.test(message);
    const mentionsId = message.includes(String(workItemId));
    const missingPattern = /does not exist(?: at time)?|not found|has been deleted|was deleted/i;
    const hasMissingIndicator = missingPattern.test(message);

    if (!mentionsWorkItem || !mentionsId || !hasMissingIndicator) {
      return false;
    }

    if (/at time/i.test(message)) {
      return true;
    }

    return status === 404 || status === 410;
  }

  private isHistoricalUnknownFieldError(error: any): boolean {
    const message = this.historicalErrorMessage(error);
    return /TF51535|Cannot find field/i.test(message);
  }

  // Different networks define the "Test Phase" custom field under different
  // reference names (Elisra.TestPhase vs Custom.TestPhase, or something else
  // entirely on a third network) — hardcoding candidate names and guessing is
  // inherently fragile. Resolve the project's real field list once (Fields -
  // List: GET {org}/{project}/_apis/wit/fields, supported since old TFS API
  // versions) and use whichever reference name actually matches, by
  // reference name or by friendly name. Resolves to null if the project
  // defines no such field at all.
  //
  // Caches the in-flight promise, not just the resolved value: a compare's
  // baseline and compareTo snapshots run concurrently against the same
  // provider instance, and both would otherwise read the cache before either
  // had a value to store, issuing the discovery request twice.
  private resolveHistoricalTestPhaseField(project: string, apiVersion: string | null): Promise<string | null> {
    const cached = this.historicalTestPhaseFieldByProject.get(project);
    if (cached) return cached;
    const promise = this.discoverHistoricalTestPhaseField(project, apiVersion);
    this.historicalTestPhaseFieldByProject.set(project, promise);
    return promise;
  }

  private async discoverHistoricalTestPhaseField(
    project: string,
    apiVersion: string | null,
  ): Promise<string | null> {
    const fieldsUrl = this.appendApiVersion(`${this.orgUrl}${project}/_apis/wit/fields`, apiVersion);
    try {
      const response = await TFSServices.getItemContent(fieldsUrl, this.token);
      const fields = Array.isArray(response?.value) ? response.value : [];
      const match =
        fields.find((field: any) =>
          HISTORICAL_OPTIONAL_WORK_ITEM_FIELDS.some(
            (candidate) => String(field?.referenceName || '').toLowerCase() === candidate.toLowerCase(),
          ),
        ) || fields.find((field: any) => /test\s*phase/i.test(String(field?.name || '')));
      const resolved = match?.referenceName ? String(match.referenceName) : null;
      if (!resolved) {
        logger.warn(`[historical-workitems] no Test Phase field defined for project '${project}'`);
      }
      return resolved;
    } catch (error: any) {
      logger.warn(
        `[historical-workitems] could not list fields for project '${project}' to resolve the ` +
          `Test Phase field name, omitting it: ${this.historicalErrorMessage(error)}`,
      );
      return null;
    }
  }

  private fetchHistoricalFieldsBatch(
    workItemsBatchUrl: string,
    idChunk: number[],
    asOf: string,
    project: string,
    fieldsForRequest: string[],
  ): Promise<any> {
    return this.limit(() =>
      TFSServices.getItemContent(workItemsBatchUrl, this.token, 'post', {
        ids: idChunk,
        asOf,
        fields: fieldsForRequest,
        errorPolicy: 'Omit',
      }),
    ).catch((error: any) => {
      // Defensive net: the resolved field name came from the project's own
      // field list, so this shouldn't fire, but if it somehow still does,
      // fall back to the required fields and poison the cache so later
      // chunks/queries for this project stop requesting it too.
      const hasOptionalField = HISTORICAL_OPTIONAL_WORK_ITEM_FIELDS.some((f) => fieldsForRequest.includes(f))
        || fieldsForRequest.some((f) => !HISTORICAL_REQUIRED_WORK_ITEM_FIELDS.includes(f));
      if (!hasOptionalField || !this.isHistoricalUnknownFieldError(error)) {
        throw error;
      }
      logger.warn(
        `[historical-workitems] resolved Test Phase field was rejected by workitemsbatch for ` +
          `project '${project}'; retrying without it: ${this.historicalErrorMessage(error)}`,
      );
      this.historicalTestPhaseFieldByProject.set(project, Promise.resolve(null));
      return this.limit(() =>
        TFSServices.getItemContent(workItemsBatchUrl, this.token, 'post', {
          ids: idChunk,
          asOf,
          fields: HISTORICAL_REQUIRED_WORK_ITEM_FIELDS,
          errorPolicy: 'Omit',
        }),
      );
    });
  }

  private async fetchHistoricalWorkItemsBatch(
    project: string,
    ids: number[],
    asOf: string,
    apiVersion: string | null,
  ): Promise<{ items: any[]; skippedWorkItemIds: number[] }> {
    const workItemsBatchUrl = this.appendApiVersion(
      `${this.orgUrl}${project}/_apis/wit/workitemsbatch`,
      apiVersion,
    );
    // Resolved once per project, before any chunk starts, so every chunk
    // shares the same field list — no per-request guessing or retry race.
    const testPhaseField = await this.resolveHistoricalTestPhaseField(project, apiVersion);
    const fieldsForRequest = testPhaseField
      ? [...HISTORICAL_REQUIRED_WORK_ITEM_FIELDS, testPhaseField]
      : HISTORICAL_REQUIRED_WORK_ITEM_FIELDS;
    const idChunks = this.chunkHistoricalWorkItemIds(ids);
    try {
      const chunkResults = await Promise.all(
        idChunks.map((idChunk) =>
          // ADO rejects a workitemsbatch request that combines `fields` with
          // `$expand` in the same call ("the expand parameter can not be used
          // with the fields parameter"), so fields and relations are fetched
          // in two separate batched passes and merged by id below.
          // errorPolicy: 'Omit' keeps one inaccessible/deleted work item from
          // failing the whole chunk (ADO's default is 'Fail'), matching the
          // per-item fallback's tolerance for missing items.
          // Each pass gets its own this.limit(...) slot (rather than wrapping
          // both in one) so the two concurrent calls per chunk still count as
          // two units against the shared concurrency cap, not one — otherwise
          // the real ceiling on simultaneous ADO calls would silently double.
          Promise.all([
            this.fetchHistoricalFieldsBatch(workItemsBatchUrl, idChunk, asOf, project, fieldsForRequest),
            this.limit(() =>
              TFSServices.getItemContent(workItemsBatchUrl, this.token, 'post', {
                ids: idChunk,
                asOf,
                $expand: 'Relations',
                errorPolicy: 'Omit',
              }),
            ),
          ]).then(([fieldsBatch, relationsBatch]) => {
            const relationsById = new Map<number, any[]>();
            (Array.isArray(relationsBatch?.value) ? relationsBatch.value : []).forEach(
              (item: any) => {
                const relId = Number(item?.id);
                if (Number.isFinite(relId)) {
                  relationsById.set(relId, Array.isArray(item?.relations) ? item.relations : []);
                }
              },
            );

            const fieldsValue = Array.isArray(fieldsBatch?.value) ? fieldsBatch.value : [];
            const returnedIds = new Set<number>(fieldsValue.map((item: any) => Number(item?.id)));
            const items = fieldsValue.map((item: any) => ({
              ...item,
              relations: relationsById.get(Number(item?.id)) || [],
            }));
            const skippedWorkItemIds = idChunk.filter((id) => !returnedIds.has(id));
            if (skippedWorkItemIds.length > 0) {
              logger.warn(
                `[historical-workitems] workitemsbatch omitted ${skippedWorkItemIds.length} ` +
                  `inaccessible/missing work item(s) for asOf ${asOf}: ${skippedWorkItemIds.join(', ')}`,
              );
            }
            return { items, skippedWorkItemIds };
          }),
        ),
      );
      return {
        items: chunkResults.flatMap((chunk) => chunk.items),
        skippedWorkItemIds: chunkResults.flatMap((chunk) => chunk.skippedWorkItemIds),
      };
    } catch (error: any) {
      logger.warn(
        `[historical-workitems] workitemsbatch failed${
          apiVersion ? ` (api-version=${apiVersion})` : ''
        }, falling back to per-item retrieval: ${error?.message || error}`,
      );
      const asOfParam = encodeURIComponent(asOf);
      const responses = await Promise.all(
        ids.map((id) =>
          this.limit(async () => {
            const itemUrl = this.appendApiVersion(
              `${this.orgUrl}${project}/_apis/wit/workitems/${id}?$expand=Relations&asOf=${asOfParam}`,
              apiVersion,
            );
            try {
              const item = await TFSServices.getItemContent(itemUrl, this.token);
              return { id, item, skipped: false };
            } catch (itemError: any) {
              if (this.isHistoricalMissingWorkItemError(itemError, id)) {
                logger.warn(
                  `[historical-workitems] skipping work item ${id} for asOf ${asOf}: ${this.historicalErrorMessage(itemError)}`,
                );
                return { id, item: null, skipped: true };
              }
              throw itemError;
            }
          }),
        ),
      );
      return {
        items: responses
          .filter((entry) => !entry.skipped && entry.item && typeof entry.item === 'object')
          .map((entry) => entry.item),
        skippedWorkItemIds: responses.filter((entry) => entry.skipped).map((entry) => entry.id),
      };
    }
  }

  private async executeHistoricalQueryAtAsOf(
    project: string,
    queryId: string,
    asOfIso: string,
  ): Promise<{ queryDefinition: any; queryResult: any; apiVersion: string | null }> {
    try {
      const { apiVersion, result } = await this.withHistoricalApiVersionFallback(
        'historical-query-execution',
        async (resolvedApiVersion) => {
          const queryDefUrl = this.appendApiVersion(
            `${this.orgUrl}${project}/_apis/wit/queries/${encodeURIComponent(queryId)}?$expand=all`,
            resolvedApiVersion,
          );
          const queryDefinition = await TFSServices.getItemContent(queryDefUrl, this.token);

          const wiqlText = String(queryDefinition?.wiql || '').trim();
          let queryResult: any = null;
          try {
            if (!wiqlText) {
              throw new Error(`Could not resolve WIQL text for query ${queryId}`);
            }
            const wiqlWithAsOf = this.appendAsOfToWiql(wiqlText, asOfIso);
            if (!wiqlWithAsOf) {
              throw new Error(`Could not build WIQL for historical query ${queryId}`);
            }
            const executeUrl = this.appendApiVersion(
              `${this.orgUrl}${project}/_apis/wit/wiql?$top=2147483646&timePrecision=true`,
              resolvedApiVersion,
            );
            queryResult = await TFSServices.getItemContent(executeUrl, this.token, 'post', {
              query: wiqlWithAsOf,
            });
          } catch (inlineWiqlError: any) {
            logger.warn(
              `[historical-query-execution] inline WIQL failed for query ${queryId}${
                resolvedApiVersion ? ` (api-version=${resolvedApiVersion})` : ''
              }, trying WIQL-by-id fallback: ${inlineWiqlError?.message || inlineWiqlError}`,
            );
            const executeByIdUrl = this.appendApiVersion(
              `${this.orgUrl}${project}/_apis/wit/wiql/${encodeURIComponent(
                queryId,
              )}?$top=2147483646&timePrecision=true&asOf=${encodeURIComponent(asOfIso)}`,
              resolvedApiVersion,
            );
            try {
              queryResult = await TFSServices.getItemContent(executeByIdUrl, this.token);
            } catch (byIdError: any) {
              byIdError._historicalFallbackExhausted = true;
              throw byIdError;
            }
          }
          return { queryDefinition, queryResult };
        },
      );
      return { ...result, apiVersion };
    } catch (err: any) {
      const raw = String(err?.response?.data?.message || err?.message || '');
      const tfMatch = raw.match(/(^|\s)(TF\d{4,6}):/i);
      if (tfMatch) {
        const tfCode = tfMatch[2];
        const friendly = new Error(
          `Azure DevOps rejected the historical query (${tfCode}): ${raw} ` +
            `The query references an area or iteration path that no longer exists. ` +
            `Please open the query in Azure DevOps and fix the filter.`,
        ) as any;
        friendly.response = err?.response;
        friendly.status = err?.response?.status ?? err?.status ?? 400;
        friendly.code = tfCode;
        throw friendly;
      }
      throw err;
    }
  }

  private toHistoricalWorkItemSnapshot(project: string, workItem: any): HistoricalWorkItemSnapshot {
    const fields = (workItem?.fields || {}) as Record<string, unknown>;
    const id = Number(workItem?.id || fields['System.Id'] || 0);
    const workItemType = this.normalizeHistoricalCompareValue(fields['System.WorkItemType']);
    const testPhaseRaw =
      fields['Elisra.TestPhase'] ??
      fields['Custom.TestPhase'] ??
      fields['Elisra.Testphase'] ??
      fields['Custom.Testphase'];
    const relatedLinkCount = Array.isArray(workItem?.relations) ? workItem.relations.length : 0;

    return {
      id,
      workItemType,
      title: this.normalizeHistoricalCompareValue(fields['System.Title']),
      state: this.normalizeHistoricalCompareValue(fields['System.State']),
      areaPath: this.normalizeHistoricalCompareValue(fields['System.AreaPath']),
      iterationPath: this.normalizeHistoricalCompareValue(fields['System.IterationPath']),
      versionId: this.toHistoricalRevision(workItem?.rev ?? fields['System.Rev']),
      versionTimestamp: this.normalizeHistoricalCompareValue(fields['System.ChangedDate']),
      description: this.rawHistoricalRichText(fields['System.Description']),
      steps: this.rawHistoricalRichText(fields['Microsoft.VSTS.TCM.Steps']),
      testPhase: this.normalizeTestPhaseValue(testPhaseRaw),
      relatedLinkCount,
      workItemUrl: `${this.orgUrl}${project}/_workitems/edit/${id}`,
    };
  }

  private async getHistoricalSnapshot(
    project: string,
    queryId: string,
    asOfInput: string,
  ): Promise<HistoricalSnapshotResult> {
    const asOf = this.normalizeHistoricalAsOf(asOfInput);
    const { queryDefinition, queryResult, apiVersion } = await this.executeHistoricalQueryAtAsOf(
      project,
      queryId,
      asOf,
    );
    const ids = this.extractHistoricalWorkItemIds(queryResult);

    if (ids.length === 0) {
      return {
        queryId,
        queryName: String(queryDefinition?.name || queryId),
        asOf,
        total: 0,
        rows: [],
        snapshotMap: new Map<number, HistoricalWorkItemSnapshot>(),
        skippedWorkItemIds: [],
      };
    }

    const { items: values, skippedWorkItemIds } = await this.fetchHistoricalWorkItemsBatch(
      project,
      ids,
      asOf,
      apiVersion,
    );
    const rows = values
      .map((workItem: any) => this.toHistoricalWorkItemSnapshot(project, workItem))
      .sort((a: HistoricalWorkItemSnapshot, b: HistoricalWorkItemSnapshot) => a.id - b.id);
    const snapshotMap = new Map<number, HistoricalWorkItemSnapshot>();
    for (const row of rows) {
      snapshotMap.set(row.id, row);
    }

    return {
      queryId,
      queryName: String(queryDefinition?.name || queryId),
      asOf,
      total: rows.length,
      rows,
      snapshotMap,
      skippedWorkItemIds,
    };
  }

  private async collectHistoricalQueries(
    root: any,
    parentPath = '',
    acc: HistoricalQueryListItem[] = [],
    visited = new Set<string>(),
  ): Promise<HistoricalQueryListItem[]> {
    if (!root) {
      return acc;
    }

    const name = String(root?.name || '').trim();
    const currentPath = parentPath && name ? `${parentPath}/${name}` : name || parentPath;

    if (!root?.isFolder) {
      const id = String(root?.id || '').trim();
      if (id) {
        acc.push({
          id,
          queryName: name || id,
          path: parentPath || 'Shared Queries',
        });
      }
      return acc;
    }

    const folderId = String(root?.id || '').trim();
    if (folderId && visited.has(folderId)) {
      return acc;
    }
    if (folderId) {
      visited.add(folderId);
    }

    try {
      await this.ensureQueryChildren(root);
    } catch (err: any) {
      logger.warn(
        `collectHistoricalQueries: failed to expand folder "${name}" (id=${folderId}): ${err.message}`,
      );
      return acc;
    }
    const children = Array.isArray(root?.children) ? root.children : [];
    await Promise.all(
      children.map((child: any) =>
        this.collectHistoricalQueries(child, currentPath || 'Shared Queries', acc, visited),
      ),
    );
    return acc;
  }

  /**
   * Returns a flat list of shared queries for historical/as-of execution.
   */
  async GetHistoricalQueries(project: string, path: string = 'shared'): Promise<HistoricalQueryListItem[]> {
    const normalizedPath = this.normalizeHistoricalQueryPath(path);
    // Azure DevOps WIT query tree endpoint enforces $depth range 0..2.
    const depth = 2;
    const { result: root } = await this.withHistoricalApiVersionFallback(
      'historical-queries-list',
      (apiVersion) => {
        const url = this.appendApiVersion(
          `${this.orgUrl}${project}/_apis/wit/queries/${normalizedPath}?$depth=${depth}&$expand=all`,
          apiVersion,
        );
        return TFSServices.getItemContent(url, this.token);
      },
    );
    const normalizedRoot = this.normalizeHistoricalQueryRoot(root);
    const items = (await this.collectHistoricalQueries(normalizedRoot)).filter((query) => query.id !== '');
    items.sort((a, b) => {
      const aDepth = a.path.split('/').length;
      const bDepth = b.path.split('/').length;
      if (aDepth !== bDepth) return bDepth - aDepth;
      const byPath = a.path.localeCompare(b.path);
      if (byPath !== 0) return byPath;
      return a.queryName.localeCompare(b.queryName);
    });
    return items;
  }

  /**
   * Runs a shared query as-of a specific date-time and returns a flat work-item table snapshot.
   */
  async GetHistoricalQueryResults(queryId: string, project: string, asOfInput: string): Promise<any> {
    const snapshot = await this.getHistoricalSnapshot(project, queryId, asOfInput);
    return {
      queryId: snapshot.queryId,
      queryName: snapshot.queryName,
      asOf: snapshot.asOf,
      total: snapshot.total,
      skippedWorkItemsCount: snapshot.skippedWorkItemIds.length,
      rows: snapshot.rows.map((row) => ({
        id: row.id,
        workItemType: row.workItemType,
        title: row.title,
        state: row.state,
        areaPath: row.areaPath,
        iterationPath: row.iterationPath,
        versionId: row.versionId,
        versionTimestamp: row.versionTimestamp,
        workItemUrl: row.workItemUrl,
      })),
    };
  }

  /**
   * Compares a shared query between two date-time baselines using the feature's noise-control fields.
   */
  async CompareHistoricalQueryResults(
    queryId: string,
    project: string,
    baselineAsOfInput: string,
    compareToAsOfInput: string,
  ): Promise<any> {
    const [baseline, compareTo] = await Promise.all([
      this.getHistoricalSnapshot(project, queryId, baselineAsOfInput),
      this.getHistoricalSnapshot(project, queryId, compareToAsOfInput),
    ]);

    const allIds = new Set<number>([
      ...Array.from(baseline.snapshotMap.keys()),
      ...Array.from(compareTo.snapshotMap.keys()),
    ]);
    const sortedIds = Array.from(allIds.values()).sort((a, b) => a - b);
    const testStepParserHelper = new TestStepParserHelper(this.orgUrl, this.token);

    const rows = await Promise.all(sortedIds.map(async (id) => {
      const baselineRow = baseline.snapshotMap.get(id) || null;
      const compareToRow = compareTo.snapshotMap.get(id) || null;
      const workItemType = compareToRow?.workItemType || baselineRow?.workItemType || '';
      const isTestCase = this.isTestCaseType(workItemType);

      if (baselineRow && !compareToRow) {
        return {
          id,
          workItemType,
          title: baselineRow.title,
          baselineRevisionId: baselineRow.versionId,
          compareToRevisionId: null,
          compareStatus: 'Deleted',
          changedFields: [],
          differences: [],
          workItemUrl: baselineRow.workItemUrl,
        };
      }

      if (!baselineRow && compareToRow) {
        return {
          id,
          workItemType,
          title: compareToRow.title,
          baselineRevisionId: null,
          compareToRevisionId: compareToRow.versionId,
          compareStatus: 'Added',
          changedFields: [],
          differences: [],
          workItemUrl: compareToRow.workItemUrl,
        };
      }

      const safeBaseline = baselineRow as HistoricalWorkItemSnapshot;
      const safeCompareTo = compareToRow as HistoricalWorkItemSnapshot;
      const changedFields: string[] = [];

      const descriptionChanged =
        this.canonicalizeHistoricalRichTextForCompare(safeBaseline.description) !==
        this.canonicalizeHistoricalRichTextForCompare(safeCompareTo.description);
      const stepsChanged =
        isTestCase &&
        this.canonicalizeHistoricalRichTextForCompare(safeBaseline.steps) !==
          this.canonicalizeHistoricalRichTextForCompare(safeCompareTo.steps);

      if (descriptionChanged) {
        changedFields.push('Description');
      }
      if (safeBaseline.title !== safeCompareTo.title) {
        changedFields.push('Title');
      }
      if (safeBaseline.state !== safeCompareTo.state) {
        changedFields.push('State');
      }
      if (stepsChanged) {
        changedFields.push('Steps');
      }
      if (safeBaseline.testPhase !== safeCompareTo.testPhase) {
        changedFields.push('Test Phase');
      }
      if (isTestCase && safeBaseline.relatedLinkCount !== safeCompareTo.relatedLinkCount) {
        changedFields.push('Related Link Count');
      }

      const differences = await Promise.all(
        changedFields.map(async (field) => {
          switch (field) {
            case 'Description':
              return { field, baseline: safeBaseline.description, compareTo: safeCompareTo.description };
            case 'Title':
              return { field, baseline: safeBaseline.title, compareTo: safeCompareTo.title };
            case 'State':
              return { field, baseline: safeBaseline.state, compareTo: safeCompareTo.state };
            case 'Steps': {
              const parsed = await this.parseHistoricalStepsForDiff(
                testStepParserHelper,
                safeBaseline.steps,
                safeCompareTo.steps,
              );
              return {
                field,
                baseline: safeBaseline.steps,
                compareTo: safeCompareTo.steps,
                ...(parsed || {}),
              };
            }
            case 'Test Phase':
              return { field, baseline: safeBaseline.testPhase, compareTo: safeCompareTo.testPhase };
            case 'Related Link Count':
              return {
                field,
                baseline: String(safeBaseline.relatedLinkCount),
                compareTo: String(safeCompareTo.relatedLinkCount),
              };
            default:
              return { field, baseline: '', compareTo: '' };
          }
        }),
      );

      return {
        id,
        workItemType,
        title: safeCompareTo.title || safeBaseline.title,
        baselineRevisionId: safeBaseline.versionId,
        compareToRevisionId: safeCompareTo.versionId,
        compareStatus: changedFields.length > 0 ? 'Changed' : 'No changes',
        changedFields,
        differences,
        workItemUrl: safeCompareTo.workItemUrl || safeBaseline.workItemUrl,
      };
    }));

    const summary = rows.reduce(
      (acc, row) => {
        if (row.compareStatus === 'Added') acc.addedCount += 1;
        else if (row.compareStatus === 'Deleted') acc.deletedCount += 1;
        else if (row.compareStatus === 'Changed') acc.changedCount += 1;
        else acc.noChangeCount += 1;
        return acc;
      },
      { addedCount: 0, deletedCount: 0, changedCount: 0, noChangeCount: 0 },
    );

    return {
      queryId,
      queryName: compareTo.queryName || baseline.queryName || queryId,
      baseline: {
        asOf: baseline.asOf,
        total: baseline.total,
      },
      compareTo: {
        asOf: compareTo.asOf,
        total: compareTo.total,
      },
      summary: {
        ...summary,
        updatedCount: summary.changedCount,
      },
      skippedWorkItems: {
        baselineCount: baseline.skippedWorkItemIds.length,
        compareToCount: compareTo.skippedWorkItemIds.length,
        totalDistinct: new Set<number>([...baseline.skippedWorkItemIds, ...compareTo.skippedWorkItemIds])
          .size,
      },
      rows,
    };
  }

  async PopulateWorkItemsByIds(workItemsArray: any[] = [], projectName: string = ''): Promise<any[]> {
    const baseUrl = `${this.orgUrl}${projectName}/_apis/wit/workitemsbatch`;
    // On-prem Azure DevOps Server rejects this POST with HTTP 400 unless an
    // api-version is explicitly set on the URL. Use the same fallback chain
    // (7.1 -> 5.1 -> no version) the historical batch hydration already uses,
    // so the helper stays compatible with ADO cloud and older on-prem tenants.
    const postBatch = (currentIds: any[]) =>
      this.withHistoricalApiVersionFallback('populate-workitems-batch', (apiVersion) =>
        TFSServices.getItemContent(this.appendApiVersion(baseUrl, apiVersion), this.token, 'post', {
          $expand: 'All',
          ids: currentIds,
        }),
      ).then(({ result }) => result);

    const res: any[] = [];
    const divByMax = Math.floor(workItemsArray.length / 200);
    const modulusByMax = workItemsArray.length % 200;
    for (let i = 0; i < divByMax; i++) {
      const from = i * 200;
      const to = (i + 1) * 200;
      const currentIds = workItemsArray.slice(from, to);
      try {
        const subRes = await postBatch(currentIds);
        res.push(...subRes.value);
      } catch (error) {
        // JSON.stringify(error) on an AxiosError calls its own .toJSON(), which serializes
        // config.auth.password / config.headers.Authorization — the PAT, in plaintext. Pass
        // the error as meta instead and let the logger's redact format scrub it.
        logger.error(`error populating workitems array`, error);
        return [];
      }
    }
    if (modulusByMax !== 0) {
      try {
        const currentIds = workItemsArray.slice(workItemsArray.length - modulusByMax, workItemsArray.length);
        const subRes = await postBatch(currentIds);
        res.push(...subRes.value);
      } catch (error) {
        // JSON.stringify(error) on an AxiosError calls its own .toJSON(), which serializes
        // config.auth.password / config.headers.Authorization — the PAT, in plaintext. Pass
        // the error as meta instead and let the logger's redact format scrub it.
        logger.error(`error populating workitems array`, error);
        return [];
      }
    }

    return res;
  }

  async GetModeledQueryResults(results: any, project: string) {
    let ticketsDataProvider = new TicketsDataProvider(this.orgUrl, this.token);
    var queryResult: Query = new Query();
    queryResult.asOf = results.asOf;
    queryResult.queryResultType = results.queryResultType;
    queryResult.queryType = results.queryType;
    if (results.queryType == QueryType.Flat) {
      //     //Flat Query
      //TODo: attachment
      //TODO:check if wi.relations exist
      //TODO: add attachment to any list from 1
      for (var j = 0; j < results.workItems.length; j++) {
        let wi = await ticketsDataProvider.GetWorkItem(project, results.workItems[j].id);

        queryResult.workItems[j] = new Workitem();
        queryResult.workItems[j].url = results.workItems[j].url;
        queryResult.workItems[j].fields = new Array(results.columns.length);
        if (wi.relations != null) {
          queryResult.workItems[j].attachments = wi.relations;
        }
        var rel = new QueryAllTypes();
        for (var i = 0; i < results.columns.length; i++) {
          queryResult.columns[i] = new Column();
          queryResult.workItems[j].fields[i] = new value();
          queryResult.columns[i].name = results.columns[i].name;
          queryResult.columns[i].referenceName = results.columns[i].referenceName;
          queryResult.columns[i].url = results.columns[i].url;
          if (results.columns[i].referenceName.toUpperCase() == 'SYSTEM.ID') {
            queryResult.workItems[j].fields[i].value = wi.id.toString();
            queryResult.workItems[j].fields[i].name = 'ID';
          } else if (
            results.columns[i].referenceName.toUpperCase() == 'SYSTEM.ASSIGNEDTO' &&
            wi.fields[results.columns[i].referenceName] != null
          )
            queryResult.workItems[j].fields[i].value =
              wi.fields[results.columns[i].referenceName].displayName;
          else {
            let s: string = wi.fields[results.columns[i].referenceName];
            queryResult.workItems[j].fields[i].value = wi.fields[results.columns[i].referenceName];
            queryResult.workItems[j].fields[i].name = results.columns[i].name;
          }
        }
      }
    } //Tree Query
    else {
      this.BuildColumns(results, queryResult);
      for (var j = 0; j < results.workItemRelations.length; j++) {
        if (results.workItemRelations[j].target != null) {
          let wiT = await ticketsDataProvider.GetWorkItem(project, results.workItemRelations[j].target.id);
          // var rel = new QueryAllTypes();
          queryResult.workItems[j] = new Workitem();
          queryResult.workItems[j].url = wiT.url;
          queryResult.workItems[j].fields = new Array(results.columns.length);
          if (wiT.relations != null) {
            queryResult.workItems[j].attachments = wiT.relations;
          }
          // rel.q = queryResult;
          for (i = 0; i < queryResult.columns.length; i++) {
            //..  rel.q.workItems[j].fields[i] = new value();
            queryResult.workItems[j].fields[i] = new value();
            queryResult.workItems[j].fields[i].name = queryResult.columns[i].name;
            if (
              results.columns[i].referenceName.toUpperCase() == 'SYSTEM.ASSIGNEDTO' &&
              wiT.fields[results.columns[i].referenceName] != null
            )
              queryResult.workItems[j].fields[i].value =
                wiT.fields[results.columns[i].referenceName].displayName;
            else queryResult.workItems[j].fields[i].value = wiT.fields[queryResult.columns[i].referenceName];
            //}
          }
          if (results.workItemRelations[j].source != null)
            queryResult.workItems[j].Source = results.workItemRelations[j].source.id;
        }
      }
    }
    return queryResult;
  }

  //Build columns
  BuildColumns(results: any, queryResult: Query) {
    for (var i = 0; i < results.columns.length; i++) {
      queryResult.columns[i] = new Column();
      queryResult.columns[i].name = results.columns[i].name;
      queryResult.columns[i].referenceName = results.columns[i].referenceName;
      queryResult.columns[i].url = results.columns[i].url;
    }
  }

  async GetIterationsByTeamName(projectName: string, teamName: string): Promise<any[]> {
    let res: any;
    let url;
    if (teamName) {
      url = `${this.orgUrl}${projectName}/${teamName}/_apis/work/teamsettings/iterations`;
    } else {
      url = `${this.orgUrl}${projectName}/_apis/work/teamsettings/iterations`;
    }
    res = await TFSServices.getItemContent(url, this.token, 'get');
    return res;
  } //GetIterationsByTeamName

  async CreateNewWorkItem(projectName: string, wiBody: any, wiType: string, byPass: boolean) {
    let url = `${this.orgUrl}${projectName}/_apis/wit/workitems/$${wiType}?bypassRules=${String(
      byPass,
    ).toString()}`;
    return TFSServices.getItemContent(url, this.token, 'POST', wiBody, {
      'Content-Type': 'application/json-patch+json',
    });
  } //CreateNewWorkItem

  async GetWorkitemAttachments(project: string, id: string) {
    let attachmentList: Array<any> = [];
    let ticketsDataProvider = new TicketsDataProvider(this.orgUrl, this.token);
    try {
      let wi = await ticketsDataProvider.GetWorkItem(project, id);
      if (!wi?.relations) return [];
      await Promise.all(
        wi.relations.map(async (relation: any) => {
          if (relation.rel == 'AttachedFile') {
            let attachment = JSON.parse(JSON.stringify(relation));
            attachment.downloadUrl = `${relation.url}/${relation.attributes.name}`;
            attachmentList.push(attachment);
          }
        }),
      );
      return attachmentList;
    } catch (e) {
      // JSON.stringify(e) on an Error returns "{}" — own enumerable props only, message/stack
      // are non-enumerable — so this logged literally nothing useful. Pass it as meta instead.
      logger.error(`error fetching attachments for work item ${id}`, e);
      return [];
    }
  }

  //Get work item attachments
  async GetWorkitemAttachmentsJSONData(project: string, attachmentId: string) {
    let wiuRL = `${this.orgUrl}${project}/_apis/wit/attachments/${attachmentId}`;
    let attachment = await TFSServices.getItemContent(wiuRL, this.token);
    return attachment;
  }

  //Update work item
  async UpdateWorkItem(projectName: string, wiBody: any, workItemId: number, byPass: boolean) {
    let res: any;
    let url: string = `${this.orgUrl}${projectName}/_apis/wit/workitems/${workItemId}?bypassRules=${String(
      byPass,
    ).toString()}`;
    res = await TFSServices.getItemContent(url, this.token, 'patch', wiBody, {
      'Content-Type': 'application/json-patch+json',
    });
    return res;
  } //CreateNewWorkItem

  private async structureAllQueryPath(rootQuery: any, parentId: any = null): Promise<any> {
    try {
      if (!rootQuery.hasChildren) {
        if (!rootQuery.isFolder) {
          let sysOverviewNode = null;
          let knownBugsNode = null;
          if (rootQuery.queryType === 'flat' && this.matchesBugCondition(rootQuery.wiql)) {
            //Add this to the known bugs query tree
            knownBugsNode = {
              id: rootQuery.id,
              pId: parentId,
              value: rootQuery.name,
              title: rootQuery.name,
              queryType: rootQuery.queryType,
              columns: rootQuery.columns,
              wiql: rootQuery._links.wiql ?? undefined,
              isValidQuery: true,
            };
          }
          sysOverviewNode = {
            id: rootQuery.id,
            pId: parentId,
            value: rootQuery.name,
            title: rootQuery.name,
            queryType: rootQuery.queryType,
            columns: rootQuery.columns,
            wiql: rootQuery._links.wiql ?? undefined,
            isValidQuery: true,
          };

          return { tree1: sysOverviewNode, tree2: knownBugsNode };
        } else {
          return { tree1: null, tree2: null };
        }
      }

      if (!rootQuery.children) {
        const queryUrl = `${rootQuery.url}?$depth=2&$expand=all`;
        const currentQuery = await TFSServices.getItemContent(queryUrl, this.token);
        return currentQuery
          ? await this.structureAllQueryPath(currentQuery, currentQuery.id)
          : { tree1: null, tree2: null };
      }

      // Process children recursively
      const childResults = await Promise.all(
        rootQuery.children.map((child: any) => this.structureAllQueryPath(child, rootQuery.id)),
      );

      // Build tree
      const sysOverviewNodeTreeChildren = childResults
        .map((res: any) => res.tree1)
        .filter((child: any) => child !== null);
      const sysOverviewNode =
        sysOverviewNodeTreeChildren.length > 0
          ? {
              id: rootQuery.id,
              pId: parentId,
              value: rootQuery.name,
              title: rootQuery.name,
              children: sysOverviewNodeTreeChildren,
              columns: rootQuery.columns,
            }
          : null;

      const knownBugsTreeChildren = childResults
        .map((res: any) => res.tree2)
        .filter((child: any) => child !== null);
      const knownBugs =
        knownBugsTreeChildren.length > 0
          ? {
              id: rootQuery.id,
              pId: parentId,
              value: rootQuery.name,
              title: rootQuery.name,
              children: knownBugsTreeChildren,
              columns: rootQuery.columns,
            }
          : null;

      return { tree1: sysOverviewNode, tree2: knownBugs };
    } catch (err: any) {
      logger.error(
        `Error occurred while constructing the query list ${err.message} with query ${JSON.stringify(
          rootQuery,
        )}`,
      );
      throw err;
    }
  }

  /**
   * Recursively structures fetched queries into two hierarchical trees (tree1 and tree2)
   * by matching WIQL against allowed Source/Target types and optional area filters.
   * Supports leaf queries of type:
   * - oneHop (when includeOneHopQueries === true)
   * - tree (when includeTreeQueries === true)
   * - flat (when includeFlatQueries === true)
   *
   * @param rootQuery - The root query object to process. It may contain children or be a leaf node.
   * @param onlyTestReq - A boolean flag that, when true, suppresses adding matching queries to tree1.
   * @param parentId - The ID of the parent node, used to maintain the hierarchy. Defaults to `null`.
   * @param sources - Allowed Source work item types to match in WIQL.
   * @param targets - Allowed Target work item types to match in WIQL.
   * @param sourceAreaFilter - Optional area path filter for the Source side (leaf name substring match).
   * @param targetAreaFilter - Optional area path filter for the Target side (leaf name substring match).
   * @param includeTreeQueries - Include 'tree' queries in addition to 'oneHop'. Defaults to `false`.
   * @param excludedFolderNames - Optional list of folder names to skip entirely (case-insensitive exact match).
   * @param includeFlatQueries - Include 'flat' queries (matched by [System.WorkItemType] and [System.AreaPath]). Defaults to `false`.
   * @param includeOneHopQueries - Include 'oneHop' queries. Defaults to `true` for legacy callers.
   * @returns A promise resolving to an object with `tree1` and `tree2` nodes, or `null` for each when none match.
   * @throws Logs an error if an exception occurs during processing.
   */
  private async structureFetchedQueries(
    rootQuery: any,
    onlyTestReq: boolean,
    parentId: any = null,
    sources: string[],
    targets: string[],
    sourceAreaFilter?: string,
    targetAreaFilter?: string,
    includeTreeQueries: boolean = false,
    excludedFolderNames: string[] = [],
    includeFlatQueries: boolean = false,
    includeOneHopQueries: boolean = true,
    workItemTypeCache?: Map<string, Promise<string | null>>,
  ): Promise<any> {
    try {
      // Per-invocation cache for ID->WorkItemType lookups; avoids global state and is safe for concurrency.
      const typeCache = workItemTypeCache ?? new Map<string, Promise<string | null>>();
      const shouldSkipFolder =
        rootQuery?.isFolder &&
        excludedFolderNames.some(
          (folderName) => folderName.toLowerCase() === (rootQuery.name || '').toLowerCase(),
        );

      if (shouldSkipFolder) {
        return { tree1: null, tree2: null };
      }

      if (!rootQuery.hasChildren) {
        const isLeafCandidate =
          !rootQuery.isFolder &&
          ((includeOneHopQueries && rootQuery.queryType === 'oneHop') ||
            (includeTreeQueries && rootQuery.queryType === 'tree') ||
            (includeFlatQueries && rootQuery.queryType === 'flat'));
        if (isLeafCandidate) {
          const wiql = rootQuery.wiql;
          let tree1Node = null;
          let tree2Node = null;

          if (rootQuery.queryType === 'flat' && includeFlatQueries) {
            const allTypes = Array.from(new Set([...(sources || []), ...(targets || [])]));
            const typesOk = await this.matchesFlatWorkItemTypeConditionAsync(
              rootQuery,
              wiql,
              allTypes,
              typeCache,
            );

            if (typesOk) {
              const allowTree1 =
                !onlyTestReq &&
                (sourceAreaFilter ? this.matchesFlatAreaCondition(wiql, sourceAreaFilter || '') : true);
              const allowTree2 = targetAreaFilter
                ? this.matchesFlatAreaCondition(wiql, targetAreaFilter || '')
                : true;

              if (allowTree1) {
                tree1Node = this.buildQueryNode(rootQuery, parentId);
              }

              if (allowTree2) {
                tree2Node = this.buildQueryNode(rootQuery, parentId);
              }
            }
          } else {
            let matchesForward = false;
            if (!onlyTestReq) {
              matchesForward = await this.matchesSourceTargetConditionAsync(
                rootQuery,
                wiql,
                sources,
                targets,
                typeCache,
              );
            }
            const matchesReverse = await this.matchesSourceTargetConditionAsync(
              rootQuery,
              wiql,
              targets,
              sources,
              typeCache,
            );

            if (matchesForward) {
              const matchesAreaPath =
                sourceAreaFilter || targetAreaFilter
                  ? this.matchesAreaPathCondition(wiql, sourceAreaFilter || '', targetAreaFilter || '')
                  : true;

              if (matchesAreaPath) {
                tree1Node = this.buildQueryNode(rootQuery, parentId);
              }
            }
            if (matchesReverse) {
              const matchesReverseAreaPath =
                sourceAreaFilter || targetAreaFilter
                  ? this.matchesAreaPathCondition(wiql, targetAreaFilter || '', sourceAreaFilter || '')
                  : true;

              if (matchesReverseAreaPath) {
                tree2Node = this.buildQueryNode(rootQuery, parentId);
              }
            }
          }
          return { tree1: tree1Node, tree2: tree2Node };
        } else {
          return { tree1: null, tree2: null };
        }
      }
      // If the query has children, but they are not loaded, fetch them
      if (!rootQuery.children) {
        const queryUrl = `${rootQuery.url}?$depth=2&$expand=all`;
        const currentQuery = await TFSServices.getItemContent(queryUrl, this.token);
        if (!currentQuery) {
          return { tree1: null, tree2: null };
        }
        return await this.structureFetchedQueries(
          currentQuery,
          onlyTestReq,
          currentQuery.id,
          sources,
          targets,
          sourceAreaFilter,
          targetAreaFilter,
          includeTreeQueries,
          excludedFolderNames,
          includeFlatQueries,
          includeOneHopQueries,
          typeCache,
        );
      }

      // Process children recursively
      const childResults = await Promise.all(
        rootQuery.children.map((child: any) =>
          this.structureFetchedQueries(
            child,
            onlyTestReq,
            rootQuery.id,
            sources,
            targets,
            sourceAreaFilter,
            targetAreaFilter,
            includeTreeQueries,
            excludedFolderNames,
            includeFlatQueries,
            includeOneHopQueries,
            typeCache,
          ),
        ),
      );

      // Build tree1
      const tree1Children = childResults.map((res: any) => res.tree1).filter((child: any) => child !== null);
      const tree1Node =
        tree1Children.length > 0
          ? {
              id: rootQuery.id,
              pId: parentId,
              value: rootQuery.name,
              title: rootQuery.name,
              children: tree1Children,
            }
          : null;

      // Build tree2
      const tree2Children = childResults.map((res: any) => res.tree2).filter((child: any) => child !== null);
      const tree2Node =
        tree2Children.length > 0
          ? {
              id: rootQuery.id,
              value: rootQuery.name,
              pId: parentId,
              title: rootQuery.name,
              children: tree2Children,
            }
          : null;

      return { tree1: tree1Node, tree2: tree2Node };
    } catch (err: any) {
      logger.error(
        `Error occurred while constructing the query list with query ${JSON.stringify(rootQuery)}`,
        err,
      );
    }
  }

  /**
   * Checks if WIQL matches area path conditions for System/Software requirements filtering
   * @param wiql - The WIQL string to evaluate
   * @param sourceAreaFilter - Area path filter for source (e.g., "System" or "Software")
   * @param targetAreaFilter - Area path filter for target (e.g., "Software" or "System")
   * @returns Boolean indicating if the WIQL matches the area path conditions
   */
  private matchesAreaPathCondition(
    wiql: string,
    sourceAreaFilter: string,
    targetAreaFilter: string,
  ): boolean {
    const wiqlLower = (wiql || '').toLowerCase();
    const srcFilter = (sourceAreaFilter || '').toLowerCase().trim();
    const tgtFilter = (targetAreaFilter || '').toLowerCase().trim();

    const extractAreaPaths = (owner: 'source' | 'target'): string[] => {
      const ownerPattern = `(?:${owner}|\\[${owner}\\])`;
      const re = new RegExp(`${ownerPattern}\\.\\[system\\.areapath\\][^']*'([^']+)'`, 'gi');
      const results: string[] = [];
      let match: RegExpExecArray | null;
      while ((match = re.exec(wiqlLower)) !== null) {
        // match[1] is the quoted area path value already in lowercase (because wiqlLower)
        results.push(match[1]);
      }
      return results;
    };

    const getLeaf = (p: string): string => {
      const parts = p.split(/[\\/]/); // supports both \\ and /
      return parts[parts.length - 1] || p;
    };

    const sourceAreaPaths = extractAreaPaths('source');
    const targetAreaPaths = extractAreaPaths('target');

    // Match only against the sub-area (leaf) name, e.g. Test CMMI\\Software_Requirement -> Software_Requirement
    const hasSourceAreaPath = !srcFilter || sourceAreaPaths.some((p) => getLeaf(p).includes(srcFilter));
    const hasTargetAreaPath = !tgtFilter || targetAreaPaths.some((p) => getLeaf(p).includes(tgtFilter));

    return hasSourceAreaPath && hasTargetAreaPath;
  }

  private async matchesSourceTargetConditionAsync(
    queryNode: any,
    wiql: string,
    source: string[],
    target: string[],
    workItemTypeCache: Map<string, Promise<string | null>>,
  ): Promise<boolean> {
    /**
     * Matches source+target constraints for link WIQL.
     * For each side (Source/Target) we accept either:
     * - explicit `[System.WorkItemType]` constraints (all types must be within the allowed list), or
     * - explicit `[System.Id]` constraints when no type constraint exists (type is fetched by id and validated).
     */
    const sourceOk = await this.isLinkSideAllowedByTypeOrId(
      queryNode,
      wiql,
      'Source',
      source,
      workItemTypeCache,
    );
    if (!sourceOk) return false;
    const targetOk = await this.isLinkSideAllowedByTypeOrId(
      queryNode,
      wiql,
      'Target',
      target,
      workItemTypeCache,
    );
    return targetOk;
  }

  private async matchesFlatWorkItemTypeConditionAsync(
    queryNode: any,
    wiql: string,
    allowedTypes: string[],
    workItemTypeCache: Map<string, Promise<string | null>>,
  ): Promise<boolean> {
    return this.isFlatQueryAllowedByTypeOrId(queryNode, wiql, allowedTypes, workItemTypeCache);
  }

  // Build a normalized node object for tree outputs
  private buildQueryNode(rootQuery: any, parentId: any) {
    return {
      id: rootQuery.id,
      pId: parentId,
      value: rootQuery.name,
      title: rootQuery.name,
      queryType: rootQuery.queryType,
      columns: rootQuery.columns,
      wiql: rootQuery._links.wiql ?? undefined,
      isValidQuery: true,
    };
  }

  /** The saved query's path (or name) for log messages; never an id. */
  private describeQueryNode(queryNode: any): string {
    return String(queryNode?.path || queryNode?.name || '').trim();
  }

  private getProjectFromQueryNode(queryNode: any): string | null {
    const href =
      queryNode?._links?.wiql?.href ||
      queryNode?._links?.self?.href ||
      queryNode?.url ||
      queryNode?._links?.html?.href;
    if (!href) return null;
    return this.getProjectFromWiqlHref(String(href));
  }

  /**
   * Normalizes allowed work item types into a lowercase set.
   */
  private normalizeAllowedTypes(allowedTypes: string[]): Set<string> {
    return new Set((allowedTypes || []).map((t) => String(t).trim().toLowerCase()).filter(Boolean));
  }

  /**
   * Returns true when every value in `found` exists in `allowed`.
   */
  private areAllAllowed(found: Set<string>, allowed: Set<string>): boolean {
    for (const v of found) {
      if (!allowed.has(v)) return false;
    }
    return true;
  }

  /**
   * Builds a regex-ready field selector for WIQL.
   * - Link queries: Source/Target can appear as `Source.[...]` or `[Source].[...]`
   * - Flat queries: no owner prefix, e.g. `[System.WorkItemType]`
   */
  private buildWiqlFieldPattern(owner: 'Source' | 'Target' | null, fieldRef: string): string {
    const escapedField = String(fieldRef).replace(/\./g, '\\.');
    if (!owner) {
      return `\\[${escapedField}\\]`;
    }
    const ownerPattern = `(?:${owner}|\\[${owner}\\])`;
    return `${ownerPattern}\\.\\[${escapedField}\\]`;
  }

  /**
   * Extracts all quoted values used in `=` or `IN (...)` comparisons for a given field.
   * Returned values are trimmed and lowercased.
   *
   * Examples:
   * - `<field> = 'Epic'`
   * - `<field> IN ('Epic','Feature')`
   */
  private extractQuotedValuesForField(wiql: string, fieldPattern: string): Set<string> {
    const wiqlStr = String(wiql || '');
    const found = new Set<string>();

    const eqRe = new RegExp(`${fieldPattern}\\s*=\\s*'([^']+)'`, 'gi');
    const inRe = new RegExp(`${fieldPattern}\\s+IN\\s*\\(([^)]+)\\)`, 'gi');

    let match: RegExpExecArray | null;
    while ((match = eqRe.exec(wiqlStr)) !== null) {
      found.add(String(match[1]).trim().toLowerCase());
    }
    while ((match = inRe.exec(wiqlStr)) !== null) {
      const inner = String(match[1] || '');
      for (const mm of inner.matchAll(/'([^']+)'/g)) {
        found.add(String(mm[1]).trim().toLowerCase());
      }
    }
    return found;
  }

  /**
   * Extracts the category reference names used in `<field> IN GROUP '<category>'` clauses.
   * Example: `[System.WorkItemType] IN GROUP 'Microsoft.RequirementCategory'`
   */
  private extractGroupNamesForField(wiql: string, fieldPattern: string): string[] {
    const groupRe = new RegExp(`${fieldPattern}\\s+IN\\s+GROUP\\s+'([^']+)'`, 'gi');
    const names = new Set<string>();
    for (const m of String(wiql || '').matchAll(groupRe)) {
      names.add(String(m[1]).trim());
    }
    return [...names];
  }

  /**
   * Resolves `IN GROUP` clauses for a field to the lowercased member work item types.
   * Returns an empty set when the WIQL has no group clause, and `null` when a group
   * cannot be resolved (the query is then treated as not matching).
   */
  private async resolveGroupTypesForField(
    queryNode: any,
    wiql: string,
    fieldPattern: string,
    workItemTypeCache: Map<string, Promise<string | null>>,
  ): Promise<Set<string> | null> {
    const resolved = new Set<string>();
    const groupNames = this.extractGroupNamesForField(wiql, fieldPattern);
    if (groupNames.length === 0) return resolved;

    const project = this.getProjectFromQueryNode(queryNode);
    if (!project) return null;

    for (const groupName of groupNames) {
      const members = await this.getWorkItemTypesByCategory(
        project,
        groupName,
        workItemTypeCache,
        this.describeQueryNode(queryNode),
      );
      if (!members) return null;
      members.forEach((t) => resolved.add(t));
    }
    return resolved;
  }

  /**
   * Fetches the member work item types (lowercased) of a work item type category.
   * The in-flight promise is cached (JSON-encoded in the shared lookup cache under a
   * `category:` key) so queries referencing the same category share one request.
   */
  private async getWorkItemTypesByCategory(
    project: string,
    categoryRefName: string,
    workItemTypeCache: Map<string, Promise<string | null>>,
    queryLabel?: string,
  ): Promise<string[] | null> {
    const cacheKey = `category:${project}:${categoryRefName.toLowerCase()}`;
    let lookup = workItemTypeCache.get(cacheKey);
    if (!lookup) {
      lookup = (async (): Promise<string | null> => {
        try {
          const url = `${this.orgUrl}${project}/_apis/wit/workitemtypecategories/${encodeURIComponent(categoryRefName)}`;
          const category = await this.limit(() =>
            TFSServices.getItemContent(url, this.token, 'get', {}, {}, false),
          );
          const names: string[] = (category?.workItemTypes ?? [])
            .map((t: any) => String(t?.name || '').trim().toLowerCase())
            .filter(Boolean);
          if (names.length === 0) {
            logger.warn(
              `Work item type category "${categoryRefName}" first referenced by saved query "${queryLabel || 'unknown'}" has no work item types; treating it as no match`,
            );
            return null;
          }
          return JSON.stringify(names);
        } catch (e: any) {
          // TFSServices rethrows "could not be found" as a plain Error (no response), so a missing
          // category arrives in either shape. A saved query can reference a category this project
          // lacks (another process template); that is expected, not a failure to report as an error.
          const notFound =
            e?.response?.status === 404 || /File not found or insufficient permissions/i.test(String(e?.message));
          if (notFound) {
            logger.warn(
              `Work item type category "${categoryRefName}" first referenced by saved query "${queryLabel || 'unknown'}" was not found; treating it as no match`,
            );
          } else {
            logCaughtError(
              `Could not look up work item type category "${categoryRefName}" (first referenced by saved query "${queryLabel || 'unknown'}"):`,
              e,
            );
          }
          return null;
        }
      })();
      workItemTypeCache.set(cacheKey, lookup);
    }
    const encoded = await lookup;
    return encoded ? (JSON.parse(encoded) as string[]) : null;
  }

  /**
   * Extracts all numeric values used in `=` or `IN (...)` comparisons for a given field.
   * Supports both quoted and unquoted numbers.
   *
   * Examples:
   * - `<field> = 123`
   * - `<field> IN (123, '456')`
   */
  private extractNumericValuesForField(wiql: string, fieldPattern: string): Set<string> {
    const wiqlStr = String(wiql || '');
    const found = new Set<string>();

    const eqRe = new RegExp(`${fieldPattern}\\s*=\\s*'?([0-9]+)'?`, 'gi');
    const inRe = new RegExp(`${fieldPattern}\\s+IN\\s*\\(([^)]+)\\)`, 'gi');

    let match: RegExpExecArray | null;
    while ((match = eqRe.exec(wiqlStr)) !== null) {
      found.add(String(match[1]));
    }
    while ((match = inRe.exec(wiqlStr)) !== null) {
      const inner = String(match[1] || '');
      for (const mm of inner.matchAll(/'?([0-9]+)'?/g)) {
        found.add(String(mm[1]));
      }
    }
    return found;
  }

  /**
   * Extracts work item IDs from WIQL.
   * - Link queries: pass `context` to match `Source.[System.Id]` / `Target.[System.Id]` (with or without `[Source]`)
   * - Flat queries: omit `context` to match `[System.Id]`
   */
  private extractWorkItemIdsFromWiql(wiql: string, context?: 'Source' | 'Target'): string[] {
    const fieldPattern = this.buildWiqlFieldPattern(context ?? null, 'System.Id');
    return [...this.extractNumericValuesForField(String(wiql || ''), fieldPattern).values()];
  }

  /**
   * Determines if a link-query side (Source/Target) is allowed based on WIQL constraints.
   *
   * Rules:
   * - If `allowedTypes` is empty: preserve legacy behavior by requiring that WorkItemType is present for that side.
   * - If WIQL contains a WorkItemType constraint for that side: all specified types must be within `allowedTypes`.
   * - Otherwise, if WIQL contains a System.Id constraint for that side: fetch the work item type(s) by id and validate.
   * - Otherwise: reject.
   */
  private async isLinkSideAllowedByTypeOrId(
    queryNode: any,
    wiql: string,
    context: 'Source' | 'Target',
    allowedTypes: string[],
    workItemTypeCache: Map<string, Promise<string | null>>,
  ): Promise<boolean> {
    const wiqlStr = String(wiql || '');

    // Preserve existing behavior when no allowedTypes are provided.
    if (!allowedTypes || allowedTypes.length === 0) {
      const fieldPresenceRegex = new RegExp(
        `${this.buildWiqlFieldPattern(context, 'System.WorkItemType')}`,
        'i',
      );
      return fieldPresenceRegex.test(wiqlStr);
    }

    const allowed = this.normalizeAllowedTypes(allowedTypes);
    const typeFieldPattern = this.buildWiqlFieldPattern(context, 'System.WorkItemType');
    const typesInWiql = this.extractQuotedValuesForField(wiqlStr, typeFieldPattern);
    const groupTypes = await this.resolveGroupTypesForField(
      queryNode,
      wiqlStr,
      typeFieldPattern,
      workItemTypeCache,
    );
    if (groupTypes === null) return false;
    groupTypes.forEach((t) => typesInWiql.add(t));
    if (typesInWiql.size > 0) {
      return this.areAllAllowed(typesInWiql, allowed);
    }

    const ids = this.extractWorkItemIdsFromWiql(wiqlStr, context);
    if (ids.length === 0) return false;

    const project = this.getProjectFromQueryNode(queryNode);
    if (!project) return false;

    for (const id of ids) {
      const wiType = await this.getWorkItemTypeById(project, id, workItemTypeCache, this.describeQueryNode(queryNode));
      if (!wiType) return false;
      if (!allowed.has(String(wiType).toLowerCase())) return false;
    }

    return true;
  }

  /**
   * Determines if a flat query is allowed based on WIQL constraints.
   *
   * Rules:
   * - If `allowedTypes` is empty: preserve legacy behavior by requiring that `[System.WorkItemType]` appears in WIQL.
   * - If WIQL contains a WorkItemType constraint: all specified types must be within `allowedTypes`.
   * - Otherwise, if WIQL contains `[System.Id]`: fetch the work item type(s) by id and validate.
   * - Otherwise: reject.
   */
  private async isFlatQueryAllowedByTypeOrId(
    queryNode: any,
    wiql: string,
    allowedTypes: string[],
    workItemTypeCache: Map<string, Promise<string | null>>,
  ): Promise<boolean> {
    const wiqlStr = String(wiql || '');

    // Preserve existing behavior when no allowedTypes are provided.
    if (!allowedTypes || allowedTypes.length === 0) {
      return /\[System\.WorkItemType\]/i.test(wiqlStr);
    }

    const allowed = this.normalizeAllowedTypes(allowedTypes);
    const typeFieldPattern = this.buildWiqlFieldPattern(null, 'System.WorkItemType');
    const typesInWiql = this.extractQuotedValuesForField(wiqlStr, typeFieldPattern);
    const groupTypes = await this.resolveGroupTypesForField(
      queryNode,
      wiqlStr,
      typeFieldPattern,
      workItemTypeCache,
    );
    if (groupTypes === null) return false;
    groupTypes.forEach((t) => typesInWiql.add(t));
    if (typesInWiql.size > 0) {
      return this.areAllAllowed(typesInWiql, allowed);
    }

    const ids = this.extractWorkItemIdsFromWiql(wiqlStr);
    if (ids.length === 0) return false;

    const project = this.getProjectFromQueryNode(queryNode);
    if (!project) return false;

    for (const id of ids) {
      const wiType = await this.getWorkItemTypeById(project, id, workItemTypeCache, this.describeQueryNode(queryNode));
      if (!wiType) return false;
      if (!allowed.has(String(wiType).toLowerCase())) return false;
    }

    return true;
  }

  /**
   * Fetches the work item type for a given work item ID.
   * Uses caching to avoid repeated API calls.
   *
   * @param project The project name
   * @param id The work item ID
   * @param workItemTypeCache The cache map for work item types
   * @returns The work item type or null if not found
   */
  private async getWorkItemTypeById(
    project: string,
    id: string,
    workItemTypeCache: Map<string, Promise<string | null>>,
    queryLabel?: string,
  ): Promise<string | null> {
    const cacheKey = `${project}:${id}`;
    // The in-flight promise is cached, not the settled value: the query tree is filtered with many
    // queries in parallel, and several of them often reference the same work item. Caching only
    // after the lookup finished let every one of them issue its own request (nine identical 404s
    // for one deleted work item).
    const cached = workItemTypeCache.get(cacheKey);
    if (cached) return cached;

    const lookup = (async (): Promise<string | null> => {
      try {
        const url = `${this.orgUrl}${project}/_apis/wit/workitems/${id}?fields=System.WorkItemType`;
        // printError off: a missing work item is an expected outcome here (a saved query can
        // reference one that was deleted) and is handled below, not a failure to report.
        const wi = await this.limit(() => TFSServices.getItemContent(url, this.token, 'get', {}, {}, false));
        const wiType = wi?.fields?.['System.WorkItemType'];
        return wiType ? String(wiType) : null;
      } catch (e: any) {
        if (e?.response?.status === 404) {
          // Names the saved query (what someone can go and fix), not the project: `project` here is
          // the GUID parsed from the query's link, and the record's own Project column already
          // carries the project name.
          logger.warn(
            `Work item ${id} referenced by saved query "${queryLabel || 'unknown'}" was not found; treating it as no match`
          );
        } else {
          logCaughtError(`Could not look up the type of work item ${id}:`, e);
        }
        return null;
      }
    })();
    workItemTypeCache.set(cacheKey, lookup);
    return lookup;
  }

  /**
   * Matches flat query WIQL against an area path filter by checking any referenced [System.AreaPath].
   * Compares only the leaf segment of the path and performs a case-insensitive substring match.
   */
  private matchesFlatAreaCondition(wiql: string, areaFilter: string): boolean {
    const filter = String(areaFilter || '')
      .trim()
      .toLowerCase();
    if (!filter) return true;

    const wiqlLower = String(wiql || '').toLowerCase();
    // Capture any quoted value that appears in an expression mentioning [System.AreaPath]
    const re = /\[system\.areapath\][^']*'([^']+)'/gi;
    const paths: string[] = [];
    let match: RegExpExecArray | null;
    while ((match = re.exec(wiqlLower)) !== null) {
      paths.push(match[1]);
    }

    if (paths.length === 0) return false;

    const leaf = (p: string) => {
      const parts = p.split(/[\\/]/);
      return parts[parts.length - 1] || p;
    };

    return paths.some((p) => leaf(p).includes(filter));
  }

  // check if the query is a bug query
  private matchesBugCondition(wiql: string): boolean {
    return wiql.includes(`[System.WorkItemType] = 'Bug'`);
  }

  // Filter the fields based on the columns to filter map
  private filterFieldsByColumns(
    item: any,
    columnsToFilterMap: Map<string, string>,
    resultedRefNameMap: Map<string, string>,
  ) {
    try {
      const parsedFields: any = {};
      for (const fieldName of Object.keys(item.fields)) {
        const value = item.fields[fieldName];

        // Always include System.WorkItemType and System.Title
        if (
          columnsToFilterMap.has(fieldName) ||
          fieldName === 'System.WorkItemType' ||
          fieldName === 'System.Title'
        ) {
          // If it's not in the map but we're including it anyway, add it to the resulted map
          if (!columnsToFilterMap.has(fieldName)) {
            resultedRefNameMap.set(fieldName, fieldName);
          } else {
            resultedRefNameMap.set(fieldName, columnsToFilterMap.get(fieldName) || '');
          }
          parsedFields[fieldName] = value;
        }
      }

      item.fields = { ...parsedFields };
    } catch (err: any) {
      logCaughtError('Cannot filter columns:', err);
      throw err;
    }
  }

  public async GetWorkItemTypeList(project: string) {
    try {
      const query = new URLSearchParams({ 'api-version': '5.1' }).toString();
      let url = `${this.orgUrl}${encodeURIComponent(project)}/_apis/wit/workitemtypes?${query}`;
      const { value: workItemTypes } = await TFSServices.getItemContent(url, this.token);
      const workItemTypesWithIcons = await Promise.all(
        workItemTypes.map(async (workItemType: any) => {
          let iconDataUrl: string | null = null;
          const iconUrl = workItemType?.icon?.url;

          if (iconUrl) {
            const acceptHeaders = ['image/svg+xml', 'image/png'];
            for (const accept of acceptHeaders) {
              try {
                iconDataUrl = await TFSServices.fetchAzureDevOpsImageAsBase64(
                  iconUrl,
                  this.token,
                  'get',
                  {},
                  { Accept: accept },
                );
                if (iconDataUrl) break;
              } catch (error: any) {
                logger.warn(
                  `Failed to download icon (${accept}) for work item type ${
                    workItemType?.name ?? 'unknown'
                  }: ${error?.message || error}`,
                );
              }
            }
          }

          const iconPayload = workItemType.icon
            ? { ...workItemType.icon, dataUrl: iconDataUrl }
            : iconDataUrl
              ? { id: undefined, url: undefined, dataUrl: iconDataUrl }
              : workItemType.icon;

          return {
            name: workItemType.name,
            referenceName: workItemType.referenceName,
            color: workItemType.color,
            icon: iconPayload,
            states: workItemType.states,
          };
        }),
      );

      return workItemTypesWithIcons;
    } catch (err: any) {
      logCaughtError('Error occurred during fetching work item types:', err);
      throw err;
    }
  }

  /**
   * Fetches query results and categorizes Requirement work items by their Requirement Type value.
   *
   * Behavior:
   * - Detects Requirement items by checking if `System.WorkItemType` contains "requirement" or equals
   *   "Change Request" (case-insensitive); CRs are managed at the Requirement backlog level.
   * - Resolves candidate Requirement Type fields by calling the Work Item Type Fields API for the
   *   current project (Requirement type), selecting all fields whose display name (lowercased, underscores
   *   normalized to spaces) includes "requirement type". If available, `Microsoft.VSTS.CMMI.RequirementType`
   *   is prioritized first. If no candidates are found, falls back to that known reference name.
   * - For each Requirement, uses the first non-empty value among the discovered fields as the type value.
   * - Maps the value to a standardized category header; when unmapped or empty, places the item under
   *   "Other Requirements".
   * - When `Microsoft.VSTS.Common.Priority` equals 1, the item is also added to
   *   "Precedence and Criticality of Requirements".
   *
   * @param wiqlHref - The WIQL query URL to execute.
   * @returns An object containing the categorized requirements and total processed count.
   */
  async GetCategorizedRequirementsByType(wiqlHref: string): Promise<any> {
    try {
      if (!wiqlHref) {
        throw new Error('Incorrect WIQL Link');
      }

      logger.debug('Fetching query results for categorization');
      const queryResult: QueryTree = await TFSServices.getItemContent(wiqlHref, this.token);

      if (!queryResult) {
        throw new Error('Query result failed');
      }

      // Get work item IDs from the query result
      let workItemIds: number[] = [];

      if (queryResult.workItems && Array.isArray(queryResult.workItems)) {
        // Extract IDs from the workItems array
        workItemIds = queryResult.workItems.map((wi: any) => wi.id).filter((id: number) => id);
      } else if (queryResult.workItemRelations && Array.isArray(queryResult.workItemRelations)) {
        // Extract IDs from workItemRelations (for OneHop queries)
        const idSet = new Set<number>();
        queryResult.workItemRelations.forEach((rel: any) => {
          if (rel.source?.id) idSet.add(rel.source.id);
          if (rel.target?.id) idSet.add(rel.target.id);
        });
        workItemIds = Array.from(idSet);
      } else {
        logger.warn('No work items found in query result');
        return { categories: {}, totalCount: 0 };
      }

      if (workItemIds.length === 0) {
        logger.warn('No work item IDs extracted from query result');
        return { categories: {}, totalCount: 0 };
      }

      // Define the mapping from requirement type keys to standard headers
      const typeToHeaderMap: Record<string, string> = {
        Adaptation: 'Adaptation Requirements',
        'Computer Resource': 'Computer Resource Requirements',
        'System Environment': 'CSCI Environment Requirements',
        Constraints: 'Design and Implementation Constraints',
        'Design Constrains': 'Design and Implementation Constraints',
        'Physical Constraints': 'Design and Implementation Constraints',
        'External Interface': 'External Interfaces Requirements',
        'Internal Data': 'Internal Data Requirements',
        'Internal Interface': 'Internal Interfaces Requirements',
        Logistics: 'Logistics-Related Requirements',
        Packaging: 'Packaging Requirements',
        'Human Factors': 'Personnel-Related Requirements',
        Safety: 'Safety Requirements',
        Security: 'Security and Privacy Requirements',
        'Security and Privacy': 'Security and Privacy Requirements',
        'Quality of Service': 'Software Quality Factors',
        Reliability: 'Software Quality Factors',
        'System Quality Factors': 'Software Quality Factors',
        Training: 'Training-Related Requirements',
      };

      // Define the desired order of categories
      const categoryOrder = [
        'External Interfaces Requirements',
        'Internal Interfaces Requirements',
        'Internal Data Requirements',
        'Adaptation Requirements',
        'Safety Requirements',
        'Security and Privacy Requirements',
        'CSCI Environment Requirements',
        'Computer Resource Requirements',
        'Software Quality Factors',
        'Design and Implementation Constraints',
        'Personnel-Related Requirements',
        'Training-Related Requirements',
        'Logistics-Related Requirements',
        'Other Requirements',
        'Packaging Requirements',
        'Precedence and Criticality of Requirements',
      ];

      // Initialize all categories as empty arrays (for consistent ordering)
      const categorizedRequirements: Record<string, any[]> = {};
      categoryOrder.forEach((category) => {
        categorizedRequirements[category] = [];
      });

      const project = this.getProjectFromWiqlHref(wiqlHref);
      const reqTypeFieldRefNames: string[] = project
        ? await this.getRequirementTypeFieldRefs(project)
        : ['Microsoft.VSTS.CMMI.RequirementType'];

      // Process each work item
      for (const workItemId of workItemIds) {
        try {
          const wiUrl = `${this.orgUrl}_apis/wit/workitems/${workItemId}?$expand=All`;
          const fullWi = await TFSServices.getItemContent(wiUrl, this.token);

          const workItemType = fullWi.fields['System.WorkItemType'];
          if (!(typeof workItemType === 'string' && /requirement|change request/i.test(workItemType))) {
            continue;
          }

          let trimmedType = '';
          for (const refName of reqTypeFieldRefNames) {
            const val = fullWi.fields ? fullWi.fields[refName] : undefined;
            if (val != null && String(val).trim() !== '') {
              trimmedType = String(val).trim();
              break;
            }
          }

          const categoryHeader = typeToHeaderMap[trimmedType]
            ? typeToHeaderMap[trimmedType]
            : 'Other Requirements';

          const requirementItem = {
            id: workItemId,
            title: fullWi.fields['System.Title'] || '',
            description:
              fullWi.fields['Microsoft.VSTS.CMMI.Symptom'] || fullWi.fields['System.Description'] || '',
            htmlUrl: fullWi._links?.html?.href || '',
          };

          categorizedRequirements[categoryHeader].push(requirementItem);

          const priority = fullWi.fields['Microsoft.VSTS.Common.Priority'];
          if (priority === 1) {
            categorizedRequirements['Precedence and Criticality of Requirements'].push(requirementItem);
          }
        } catch (err: any) {
          logger.warn(`Could not fetch work item ${workItemId}:`, describeError(err));
        }
      }

      // Sort items within each category by ID and remove empty categories
      const finalCategories: Record<string, any[]> = {};
      categoryOrder.forEach((category) => {
        const items = categorizedRequirements[category];
        if (items && items.length > 0) {
          finalCategories[category] = items.sort((a, b) => a.id - b.id);
        }
      });

      logger.debug(
        `Categorized ${workItemIds.length} work items into ${Object.keys(finalCategories).length} categories`,
      );

      return {
        categories: finalCategories,
        totalCount: workItemIds.length,
      };
    } catch (err: any) {
      logCaughtError('Could not fetch categorized requirements:', err);
      throw err;
    }
  }

  /**
   * Returns per-side valid column lists for trace analysis Column Settings dialog.
   * Uses the WIT field schema (~6 ADO calls, constant cost) to determine which
   * declared query columns are valid for the Requirement side vs the Test Case side.
   *
   * Known limitation: assumes one WIT type per side (determined by sampling the first
   * source + first target work item). Trace queries are single-type per side in practice.
   */
  async GetTraceColumnsByType(
    reqTestWiqlHref: string | undefined,
    testReqWiqlHref: string | undefined,
    project: string,
  ): Promise<{ 'req-test'?: { Requirement: any[]; 'Test Case': any[] }; 'test-req'?: { Requirement: any[]; 'Test Case': any[] } }> {
    const normalizeCols = (columns: any[]): any[] =>
      (columns || []).map((c: any) => ({
        referenceName: c.referenceName,
        name: c.name,
      }));

    // Sample one work item to read its System.WorkItemType.
    // In OneHop query relations: !relation.source means root (target = source WI);
    // relation.source present means link (target = target WI).
    const sampleWitType = async (relations: any[], isSource: boolean): Promise<string | undefined> => {
      let url: string | undefined;
      if (isSource) {
        const rootRel = relations.find((r) => !r.source && r.target?.url);
        url = rootRel?.target?.url;
      } else {
        const linkRel = relations.find((r) => r.source && r.target?.url);
        url = linkRel?.target?.url;
      }
      if (!url) return undefined;
      try {
        const wi: any = await TFSServices.getItemContent(url, this.token);
        return wi?.fields?.['System.WorkItemType'];
      } catch {
        return undefined;
      }
    };

    const fetchTypeFieldSet = async (typeName: string): Promise<Set<string>> => {
      const query = new URLSearchParams({ 'api-version': '5.1' }).toString();
      const url = `${this.orgUrl}${encodeURIComponent(project)}/_apis/wit/workitemtypes/${encodeURIComponent(typeName)}/fields?${query}`;
      const res = await TFSServices.getItemContent(url, this.token);
      const fields = res?.value ?? [];
      return new Set<string>((fields as any[]).map((f: any) => f.referenceName));
    };

    // Resolve per-side columns for one query independently.
    // srcIsReq: true = source WI is Requirement (req-test query), false = source WI is Test Case (test-req query).
    const resolveQuerySides = async (
      cols: any[],
      relations: any[],
      srcIsReq: boolean,
    ): Promise<{ Requirement: any[]; 'Test Case': any[] }> => {
      if (cols.length === 0) return { Requirement: [], 'Test Case': [] };
      if (relations.length === 0) {
        // No items to sample — degrade to declared columns on both sides
        return { Requirement: cols, 'Test Case': cols };
      }
      const [srcType, tgtType] = await Promise.all([
        sampleWitType(relations, true),
        sampleWitType(relations, false),
      ]);
      const reqType = srcIsReq ? srcType : tgtType;
      const tcType = srcIsReq ? tgtType : srcType;
      if (!reqType || !tcType) {
        logger.warn('GetTraceColumnsByType: could not determine WIT type names — returning declared columns for both sides');
        return { Requirement: cols, 'Test Case': cols };
      }
      const [reqFieldSet, tcFieldSet] = await Promise.all([
        fetchTypeFieldSet(reqType),
        fetchTypeFieldSet(tcType),
      ]);
      return {
        Requirement: cols.filter((c) => reqFieldSet.has(c.referenceName)),
        'Test Case': cols.filter((c) => tcFieldSet.has(c.referenceName)),
      };
    };

    try {
      const result: { 'req-test'?: { Requirement: any[]; 'Test Case': any[] }; 'test-req'?: { Requirement: any[]; 'Test Case': any[] } } = {};

      if (reqTestWiqlHref) {
        try {
          const qr: any = await TFSServices.getItemContent(reqTestWiqlHref, this.token);
          const cols = normalizeCols(qr?.columns || []);
          const relations = qr?.workItemRelations || [];
          result['req-test'] = await resolveQuerySides(cols, relations, true);
        } catch (err: any) {
          logCaughtError('GetTraceColumnsByType[req-test] failed:', err);
          result['req-test'] = { Requirement: [], 'Test Case': [] };
        }
      }

      if (testReqWiqlHref) {
        try {
          const qr: any = await TFSServices.getItemContent(testReqWiqlHref, this.token);
          const cols = normalizeCols(qr?.columns || []);
          const relations = qr?.workItemRelations || [];
          result['test-req'] = await resolveQuerySides(cols, relations, false);
        } catch (err: any) {
          logCaughtError('GetTraceColumnsByType[test-req] failed:', err);
          result['test-req'] = { Requirement: [], 'Test Case': [] };
        }
      }

      return result;
    } catch (err: any) {
      logCaughtError('GetTraceColumnsByType failed:', err);
      return {};
    }
  }
}
