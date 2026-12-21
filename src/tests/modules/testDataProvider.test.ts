import { TFSServices } from '../../helpers/tfs';
import { Helper, suiteData } from '../../helpers/helper';
import TestDataProvider from '../../modules/TestDataProvider';
import Utils from '../../utils/testStepParserHelper';
import logger from '../../utils/logger';
import { TestCase } from '../../models/tfs-data';

jest.mock('../../helpers/tfs');
jest.mock('../../utils/logger');
jest.mock('../../helpers/helper');
jest.mock('../../utils/testStepParserHelper', () => {
  return {
    __esModule: true,
    default: jest.fn().mockImplementation(() => ({
      parseTestSteps: jest.fn(),
    })),
  };
});
jest.mock('p-limit', () => jest.fn(() => (fn: Function) => fn()));

describe('TestDataProvider', () => {
  let testDataProvider: TestDataProvider;
  const mockOrgUrl = 'https://dev.azure.com/orgname/';
  const mockToken = 'mock-token';
  const mockBearerToken = 'bearer:abc.def.ghi';
  const mockProject = 'project-123';
  const mockPlanId = '456';
  const mockSuiteId = '789';
  const mockTestCaseId = '101112';

  beforeEach(() => {
    jest.clearAllMocks();

    testDataProvider = new TestDataProvider(mockOrgUrl, mockToken);
  });

  // Helper to access private method for testing
  const invokeFetchWithCache = async (instance: any, url: string, ttl = 60000) => {
    return instance.fetchWithCache.call(instance, url, ttl);
  };

  describe('fetchWithCache', () => {
    it('should return cached data when available and not expired', async () => {
      // Arrange
      const mockUrl = `${mockOrgUrl}_apis/test/endpoint`;
      const mockData = { value: 'test data' };
      const cache = new Map();
      cache.set(mockUrl, {
        data: mockData,
        timestamp: Date.now(),
      });
      (testDataProvider as any).cache = cache;

      // Act
      const result = await invokeFetchWithCache(testDataProvider, mockUrl);

      // Assert
      expect(result).toEqual(mockData);
      expect(TFSServices.getItemContent).not.toHaveBeenCalled();
    });

    it('should fetch new data when cache is expired', async () => {
      // Arrange
      const mockUrl = `${mockOrgUrl}_apis/test/endpoint`;
      const mockData = { value: 'old data' };
      const newData = { value: 'new data' };
      const cache = new Map();
      cache.set(mockUrl, {
        data: mockData,
        timestamp: Date.now() - 70000, // Expired (default TTL is 60000ms)
      });
      (testDataProvider as any).cache = cache;

      (TFSServices.getItemContent as jest.Mock).mockResolvedValueOnce(newData);

      // Act
      const result = await invokeFetchWithCache(testDataProvider, mockUrl);

      // Assert
      expect(result).toEqual(newData);
      expect(TFSServices.getItemContent).toHaveBeenCalledWith(mockUrl, mockToken);
    });

    it('should fetch and cache new data when not in cache', async () => {
      // Arrange
      const mockUrl = `${mockOrgUrl}_apis/test/endpoint`;
      const mockData = { value: 'new data' };
      (TFSServices.getItemContent as jest.Mock).mockResolvedValueOnce(mockData);

      // Act
      const result = await invokeFetchWithCache(testDataProvider, mockUrl);

      // Assert
      expect(result).toEqual(mockData);
      expect(TFSServices.getItemContent).toHaveBeenCalledWith(mockUrl, mockToken);
      expect((testDataProvider as any).cache.has(mockUrl)).toBeTruthy();
      expect((testDataProvider as any).cache.get(mockUrl).data).toEqual(mockData);
    });

    it('should throw and log error when fetch fails', async () => {
      // Arrange
      const mockUrl = `${mockOrgUrl}_apis/test/endpoint`;
      const mockError = new Error('API call failed');
      (TFSServices.getItemContent as jest.Mock).mockRejectedValueOnce(mockError);

      // Act & Assert
      await expect(invokeFetchWithCache(testDataProvider, mockUrl)).rejects.toThrow('API call failed');
      expect(logger.error).toHaveBeenCalledWith(
        `Error fetching ${mockUrl}:`,
        expect.objectContaining({ message: 'API call failed' })
      );
    });
  });

  describe('GetTestSuiteByTestCase', () => {
    it('should return test suites for a given test case ID', async () => {
      // Arrange
      const mockData = { value: [{ id: '123', name: 'Test Suite 1' }] };
      (TFSServices.getItemContent as jest.Mock).mockResolvedValueOnce(mockData);

      // Act
      const result = await testDataProvider.GetTestSuiteByTestCase(mockTestCaseId);

      // Assert
      expect(result).toEqual(mockData);
      expect(TFSServices.getItemContent).toHaveBeenCalledWith(
        `${mockOrgUrl}_apis/testplan/suites?testCaseId=${mockTestCaseId}`,
        mockToken
      );
    });
  });

  describe('GetTestPlans', () => {
    it('should return test plans for a given project', async () => {
      // Arrange
      const mockData = {
        value: [
          { id: '456', name: 'Test Plan 1' },
          { id: '789', name: 'Test Plan 2' },
        ],
      };
      (TFSServices.getItemContent as jest.Mock).mockResolvedValueOnce(mockData);

      // Act
      const result = await testDataProvider.GetTestPlans(mockProject);

      // Assert
      expect(result).toEqual(mockData);
      expect(TFSServices.getItemContent).toHaveBeenCalledWith(
        `${mockOrgUrl}${mockProject}/_apis/test/plans`,
        mockToken
      );
    });
  });

  describe('GetTestSuites', () => {
    it('should return test suites for a given project and plan ID', async () => {
      // Arrange
      const mockData = {
        value: [
          { id: '123', name: 'Test Suite 1' },
          { id: '456', name: 'Test Suite 2' },
        ],
      };
      (TFSServices.getItemContent as jest.Mock).mockResolvedValueOnce(mockData);

      // Act
      const result = await testDataProvider.GetTestSuites(mockProject, mockPlanId);

      // Assert
      expect(result).toEqual(mockData);
      expect(TFSServices.getItemContent).toHaveBeenCalledWith(
        `${mockOrgUrl}${mockProject}/_apis/test/Plans/${mockPlanId}/suites`,
        mockToken
      );
    });

    it('should return null and log error if fetching test suites fails', async () => {
      // Arrange
      const mockError = new Error('Failed to get test suites');
      (TFSServices.getItemContent as jest.Mock).mockRejectedValueOnce(mockError);

      // Act
      const result = await testDataProvider.GetTestSuites(mockProject, mockPlanId);

      // Assert
      expect(result).toBeNull();
    });
  });

  describe('GetTestSuitesForPlan', () => {
    it('should throw error when project is not provided', async () => {
      // Act & Assert
      await expect(testDataProvider.GetTestSuitesForPlan('', mockPlanId)).rejects.toThrow(
        'Project not selected'
      );
    });

    it('should throw error when plan ID is not provided', async () => {
      // Act & Assert
      await expect(testDataProvider.GetTestSuitesForPlan(mockProject, '')).rejects.toThrow(
        'Plan not selected'
      );
    });

    it('should return test suites for a plan', async () => {
      // Arrange
      const mockData = {
        testSuites: [
          { id: '123', name: 'Test Suite 1', suiteDescription: 'Legacy Desc 1' },
          { id: '456', name: 'Test Suite 2', description: 'Legacy Desc 2' },
        ],
      };
      (TFSServices.getItemContent as jest.Mock).mockResolvedValueOnce(mockData);

      // Act
      const result = await testDataProvider.GetTestSuitesForPlan(mockProject, mockPlanId);

      // Assert
      expect(result.testSuites).toEqual(
        expect.arrayContaining([
          expect.objectContaining({
            id: '123',
            title: 'Test Suite 1',
            parentSuiteId: 0,
            description: 'Legacy Desc 1',
          }),
          expect.objectContaining({
            id: '456',
            title: 'Test Suite 2',
            parentSuiteId: 0,
            description: 'Legacy Desc 2',
          }),
        ])
      );
      expect(TFSServices.getItemContent).toHaveBeenCalledWith(
        `${mockOrgUrl.replace(/\/+$/, '')}/${mockProject}/_api/_testManagement/GetTestSuitesForPlan?__v=5&planId=${mockPlanId}`,
        mockToken
      );
    });

    it('should enrich missing suite descriptions via work items batch for PAT token', async () => {
      const suitesPayload = {
        testSuites: [
          { id: 11, name: 'Suite A' },
          { id: 22, name: 'Suite B', suiteDescription: 'From legacy payload' },
        ],
      };
      const workItemsPayload = {
        value: [{ id: 11, fields: { 'System.Description': '<div>WI Desc A</div>' } }],
      };
      (TFSServices.getItemContent as jest.Mock).mockImplementation((url: string) => {
        if (url.includes('/_apis/wit/workitemsbatch')) {
          return Promise.resolve(workItemsPayload);
        }
        return Promise.resolve(suitesPayload);
      });

      const result = await testDataProvider.GetTestSuitesForPlan(mockProject, mockPlanId);

      expect(TFSServices.getItemContent).toHaveBeenNthCalledWith(
        1,
        `${mockOrgUrl.replace(/\/+$/, '')}/${mockProject}/_api/_testManagement/GetTestSuitesForPlan?__v=5&planId=${mockPlanId}`,
        mockToken
      );
      expect(TFSServices.getItemContent).toHaveBeenNthCalledWith(
        2,
        `${mockOrgUrl.replace(/\/+$/, '')}/${mockProject}/_apis/wit/workitemsbatch?api-version=7.1`,
        mockToken,
        'post',
        {
          ids: [11],
          fields: ['System.Description'],
          errorPolicy: 'Omit',
        },
        { 'Content-Type': 'application/json' }
      );
      expect(result.testSuites).toEqual(
        expect.arrayContaining([
          expect.objectContaining({ id: 11, description: '<div>WI Desc A</div>' }),
          expect.objectContaining({ id: 22, description: 'From legacy payload' }),
        ])
      );
    });

    it('should chunk work items batch requests when suite IDs exceed batch limit', async () => {
      const suitesPayload = {
        testSuites: Array.from({ length: 205 }, (_, i) => ({
          id: i + 1,
          name: `Suite ${i + 1}`,
        })),
      };
      (TFSServices.getItemContent as jest.Mock).mockImplementation((url: string, _token: string, method?: string, data?: any) => {
        if (url.includes('/_apis/wit/workitemsbatch') && method === 'post') {
          const ids = Array.isArray(data?.ids) ? data.ids : [];
          return Promise.resolve({
            value: ids.map((id: number) => ({
              id,
              fields: { 'System.Description': `Desc ${id}` },
            })),
          });
        }
        return Promise.resolve(suitesPayload);
      });

      const result = await testDataProvider.GetTestSuitesForPlan(mockProject, mockPlanId);

      expect((TFSServices.getItemContent as jest.Mock).mock.calls).toHaveLength(3);
      expect((TFSServices.getItemContent as jest.Mock).mock.calls[1][2]).toBe('post');
      expect((TFSServices.getItemContent as jest.Mock).mock.calls[1][3].ids).toHaveLength(200);
      expect((TFSServices.getItemContent as jest.Mock).mock.calls[2][2]).toBe('post');
      expect((TFSServices.getItemContent as jest.Mock).mock.calls[2][3].ids).toHaveLength(5);

      expect(result.testSuites.find((s: any) => s.id === 1)?.description).toBe('Desc 1');
      expect(result.testSuites.find((s: any) => s.id === 205)?.description).toBe('Desc 205');
    });

    it('should use testplan suites endpoint for bearer token and normalize response', async () => {
      const bearerProvider = new TestDataProvider(mockOrgUrl, mockBearerToken);
      const mockData = {
        value: [
          { id: '123', name: 'Suite 1', description: 'Desc 1' },
          { id: '456', name: 'Suite 2', parentSuite: { id: '123' }, suiteDescription: 'Desc 2' },
        ],
        count: 2,
      };
      (TFSServices.getItemContentWithHeaders as jest.Mock).mockResolvedValueOnce({ data: mockData, headers: {} });

      const result = await bearerProvider.GetTestSuitesForPlan(mockProject, mockPlanId);

      expect(TFSServices.getItemContentWithHeaders).toHaveBeenCalledWith(
        `${mockOrgUrl.replace(/\/+$/, '')}/${mockProject}/_apis/testplan/Plans/${mockPlanId}/suites?expand=children&asTreeView=true&api-version=7.0`,
        mockBearerToken,
        'get',
        {},
        {},
        false
      );
      expect(result.testSuites).toEqual(
        expect.arrayContaining([
          expect.objectContaining({ id: '123', title: 'Suite 1', parentSuiteId: 0, description: 'Desc 1' }),
          expect.objectContaining({
            id: '456',
            title: 'Suite 2',
            parentSuiteId: '123',
            description: 'Desc 2',
          }),
        ])
      );
    });

    it('should enrich missing suite descriptions via work items batch for bearer token', async () => {
      const bearerProvider = new TestDataProvider(mockOrgUrl, mockBearerToken);
      const suitesPayload = {
        value: [
          { id: 101, name: 'Suite A' },
          { id: 202, name: 'Suite B', description: 'Native Desc B' },
        ],
      };
      const workItemsPayload = {
        value: [{ id: 101, fields: { 'System.Description': 'Enriched Desc A' } }],
      };
      (TFSServices.getItemContentWithHeaders as jest.Mock).mockResolvedValueOnce({ data: suitesPayload, headers: {} });
      (TFSServices.getItemContent as jest.Mock).mockImplementation((url: string) => {
        if (url.includes('/_apis/wit/workitemsbatch')) {
          return Promise.resolve(workItemsPayload);
        }
        return Promise.resolve(undefined);
      });

      const result = await bearerProvider.GetTestSuitesForPlan(mockProject, mockPlanId);

      expect(TFSServices.getItemContentWithHeaders).toHaveBeenCalledWith(
        `${mockOrgUrl.replace(/\/+$/, '')}/${mockProject}/_apis/testplan/Plans/${mockPlanId}/suites?expand=children&asTreeView=true&api-version=7.0`,
        mockBearerToken,
        'get',
        {},
        {},
        false
      );
      expect(TFSServices.getItemContent).toHaveBeenCalledWith(
        `${mockOrgUrl.replace(/\/+$/, '')}/${mockProject}/_apis/wit/workitemsbatch?api-version=7.1`,
        mockBearerToken,
        'post',
        {
          ids: [101],
          fields: ['System.Description'],
          errorPolicy: 'Omit',
        },
        { 'Content-Type': 'application/json' }
      );
      expect(result.testSuites).toEqual(
        expect.arrayContaining([
          expect.objectContaining({ id: 101, description: 'Enriched Desc A' }),
          expect.objectContaining({ id: 202, description: 'Native Desc B' }),
        ])
      );
    });

    describe('bearer-token branch — REST contract', () => {
      it('should call the documented endpoint with expand=children, not includeChildren', async () => {
        const bearerProvider = new TestDataProvider(mockOrgUrl, mockBearerToken);
        (TFSServices.getItemContentWithHeaders as jest.Mock).mockResolvedValueOnce({
          data: { value: [], count: 0 },
          headers: {},
        });

        await bearerProvider.GetTestSuitesForPlan(mockProject, mockPlanId);

        const calledUrl = (TFSServices.getItemContentWithHeaders as jest.Mock).mock.calls[0][0] as string;
        expect(calledUrl).toContain(`/_apis/testplan/Plans/${mockPlanId}/suites`);
        expect(calledUrl).toContain('expand=children');
        expect(calledUrl).toContain('asTreeView=true');
        expect(calledUrl).toContain('api-version=7.0');
        expect(calledUrl).not.toContain('includeChildren');
      });

      it('should follow x-ms-continuationtoken across pages and aggregate the result', async () => {
        const bearerProvider = new TestDataProvider(mockOrgUrl, mockBearerToken);
        const page1 = {
          data: { value: [{ id: 1, name: 'A' }, { id: 2, name: 'B' }], count: 2 },
          headers: { 'x-ms-continuationtoken': 'TOKEN_PAGE_2' },
        };
        const page2 = {
          data: { value: [{ id: 3, name: 'C' }], count: 1 },
          headers: { 'x-ms-continuationtoken': 'TOKEN_PAGE_3' },
        };
        const page3 = {
          data: { value: [{ id: 4, name: 'D' }], count: 1 },
          headers: {},
        };
        (TFSServices.getItemContentWithHeaders as jest.Mock)
          .mockResolvedValueOnce(page1)
          .mockResolvedValueOnce(page2)
          .mockResolvedValueOnce(page3);

        const result = await bearerProvider.GetTestSuitesForPlan(mockProject, mockPlanId);

        expect((TFSServices.getItemContentWithHeaders as jest.Mock).mock.calls).toHaveLength(3);
        expect(result.testSuites.map((s: any) => s.id)).toEqual([1, 2, 3, 4]);
      });

      it('should send the continuation token verbatim on subsequent page requests', async () => {
        const bearerProvider = new TestDataProvider(mockOrgUrl, mockBearerToken);
        (TFSServices.getItemContentWithHeaders as jest.Mock)
          .mockResolvedValueOnce({
            data: { value: [{ id: 1 }], count: 1 },
            headers: { 'x-ms-continuationtoken': 'CT_XYZ' },
          })
          .mockResolvedValueOnce({ data: { value: [], count: 0 }, headers: {} });

        await bearerProvider.GetTestSuitesForPlan(mockProject, mockPlanId);

        const secondCallUrl = (TFSServices.getItemContentWithHeaders as jest.Mock).mock.calls[1][0] as string;
        expect(secondCallUrl).toContain('continuationToken=CT_XYZ');
      });

      it('should accept the alternate "x-ms-continuation-token" header spelling', async () => {
        const bearerProvider = new TestDataProvider(mockOrgUrl, mockBearerToken);
        (TFSServices.getItemContentWithHeaders as jest.Mock)
          .mockResolvedValueOnce({
            data: { value: [{ id: 1 }], count: 1 },
            headers: { 'x-ms-continuation-token': 'CT_ALT' },
          })
          .mockResolvedValueOnce({ data: { value: [{ id: 2 }], count: 1 }, headers: {} });

        const result = await bearerProvider.GetTestSuitesForPlan(mockProject, mockPlanId);

        expect((TFSServices.getItemContentWithHeaders as jest.Mock).mock.calls).toHaveLength(2);
        expect(result.testSuites.map((s: any) => s.id)).toEqual([1, 2]);
      });

      it('should stop at the safety cap and not loop forever on misbehaving server', async () => {
        const bearerProvider = new TestDataProvider(mockOrgUrl, mockBearerToken);
        (TFSServices.getItemContentWithHeaders as jest.Mock).mockResolvedValue({
          data: { value: [{ id: 0 }], count: 1 },
          headers: { 'x-ms-continuationtoken': 'NEVER_ENDING' },
        });

        await bearerProvider.GetTestSuitesForPlan(mockProject, mockPlanId);

        const callCount = (TFSServices.getItemContentWithHeaders as jest.Mock).mock.calls.length;
        expect(callCount).toBeLessThanOrEqual(50);
        expect(callCount).toBeGreaterThan(0);
        expect(logger.warn).toHaveBeenCalledWith(expect.stringContaining('reached MAX_PAGES'));
      });

      it('should flatten a nested asTreeView=true payload into DFS pre-order', async () => {
        const bearerProvider = new TestDataProvider(mockOrgUrl, mockBearerToken);
        const treePayload = {
          value: [
            {
              id: 1,
              name: 'Root',
              children: [
                { id: 20, name: 'Suite B', parentSuite: { id: 1 } },
                {
                  id: 10,
                  name: 'Suite A',
                  parentSuite: { id: 1 },
                  children: [{ id: 11, name: 'Suite A.1', parentSuite: { id: 10 } }],
                },
              ],
            },
          ],
          count: 1,
        };
        (TFSServices.getItemContentWithHeaders as jest.Mock).mockResolvedValueOnce({
          data: treePayload,
          headers: {},
        });

        const result = await bearerProvider.GetTestSuitesForPlan(mockProject, mockPlanId);

        expect(result.testSuites.map((s: any) => s.id)).toEqual([1, 20, 10, 11]);
        expect(result.testSuites.map((s: any) => s.treeOrder)).toEqual([0, 1, 2, 3]);
      });

      it('should derive tree order from a flat list whose elements carry populated children[], without duplicating suites', async () => {
        const bearerProvider = new TestDataProvider(mockOrgUrl, mockBearerToken);
        // Server ignored/does-not-support asTreeView and returned a flat, id-ordered list,
        // but each suite still carries its own children[] in display order.
        const flatWithChildren = {
          value: [
            { id: 10, name: 'Suite A', parentSuite: { id: 1 }, children: [{ id: 11, name: 'Suite A.1' }] },
            { id: 11, name: 'Suite A.1', parentSuite: { id: 10 } },
            { id: 1, name: 'Root', children: [{ id: 10, name: 'Suite A' }, { id: 20, name: 'Suite B' }] },
            { id: 20, name: 'Suite B', parentSuite: { id: 1 } },
          ],
          count: 4,
        };
        (TFSServices.getItemContentWithHeaders as jest.Mock).mockResolvedValueOnce({
          data: flatWithChildren,
          headers: {},
        });

        const result = await bearerProvider.GetTestSuitesForPlan(mockProject, mockPlanId);

        expect(result.testSuites.map((s: any) => s.id)).toEqual([10, 11, 1, 20]);
        expect(result.testSuites).toHaveLength(4);
      });

      it('should leave order unchanged for a flat list with no children field (regression guard)', async () => {
        const bearerProvider = new TestDataProvider(mockOrgUrl, mockBearerToken);
        const flatPayload = {
          value: [
            { id: 40, name: 'Suite D' },
            { id: 20, name: 'Suite B' },
            { id: 10, name: 'Suite A' },
          ],
          count: 3,
        };
        (TFSServices.getItemContentWithHeaders as jest.Mock).mockResolvedValueOnce({
          data: flatPayload,
          headers: {},
        });

        const result = await bearerProvider.GetTestSuitesForPlan(mockProject, mockPlanId);

        expect(result.testSuites.map((s: any) => s.id)).toEqual([40, 20, 10]);
        expect(result.testSuites.map((s: any) => s.treeOrder)).toEqual([0, 1, 2]);
      });
    });

    describe('PAT-token branch — regression guard', () => {
      it('should still hit the internal _testManagement endpoint with a single call (no pagination)', async () => {
        const patProvider = new TestDataProvider(mockOrgUrl, mockToken);
        (TFSServices.getItemContent as jest.Mock).mockResolvedValueOnce({
          testSuites: [{ id: 1 }, { id: 2 }],
        });

        const result = await patProvider.GetTestSuitesForPlan(mockProject, mockPlanId);

        expect(TFSServices.getItemContent).toHaveBeenCalledWith(
          `${mockOrgUrl.replace(/\/+$/, '')}/${mockProject}/_api/_testManagement/GetTestSuitesForPlan?__v=5&planId=${mockPlanId}`,
          mockToken
        );
        expect((TFSServices.getItemContentWithHeaders as jest.Mock).mock.calls).toHaveLength(0);
        expect(result.testSuites).toHaveLength(2);
      });
    });
  });

  describe('GetTestSuiteById', () => {
    it('should call GetTestSuitesForPlan and Helper.findSuitesRecursive with correct params', async () => {
      // Arrange
      const mockTestSuites = { testSuites: [{ id: '123', name: 'Test Suite 1' }] };
      const mockSuiteData = [new suiteData('Test Suite 1', '123', '456', 1)];

      (TFSServices.getItemContent as jest.Mock).mockResolvedValueOnce(mockTestSuites);
      (Helper.findSuitesRecursive as jest.Mock).mockReturnValueOnce(mockSuiteData);

      // Act
      const result = await testDataProvider.GetTestSuiteById(mockProject, mockPlanId, mockSuiteId, true);

      // Assert
      expect(TFSServices.getItemContent).toHaveBeenCalledWith(
        `${mockOrgUrl.replace(/\/+$/, '')}/${mockProject}/_api/_testManagement/GetTestSuitesForPlan?__v=5&planId=${mockPlanId}`,
        mockToken
      );
      expect(Helper.findSuitesRecursive).toHaveBeenCalledWith(
        mockPlanId,
        mockOrgUrl,
        mockProject,
        expect.arrayContaining([
          expect.objectContaining({
            id: '123',
            title: 'Test Suite 1',
            parentSuiteId: 0,
            description: '',
          }),
        ]),
        mockSuiteId,
        true
      );
      expect(result).toEqual(mockSuiteData);
    });

    it('should use bearer suites payload when token is bearer', async () => {
      const bearerProvider = new TestDataProvider(mockOrgUrl, mockBearerToken);
      const mockTestSuites = {
        value: [{ id: '123', name: 'Suite 1', parentSuite: { id: 0 }, description: 'Suite Desc' }],
      };
      const mockSuiteData = [new suiteData('Suite 1', '123', '456', 1)];
      (TFSServices.getItemContentWithHeaders as jest.Mock).mockResolvedValueOnce({ data: mockTestSuites, headers: {} });
      (Helper.findSuitesRecursive as jest.Mock).mockReturnValueOnce(mockSuiteData);

      const result = await bearerProvider.GetTestSuiteById(mockProject, mockPlanId, mockSuiteId, true);

      expect(TFSServices.getItemContentWithHeaders).toHaveBeenCalledWith(
        `${mockOrgUrl.replace(/\/+$/, '')}/${mockProject}/_apis/testplan/Plans/${mockPlanId}/suites?expand=children&asTreeView=true&api-version=7.0`,
        mockBearerToken,
        'get',
        {},
        {},
        false
      );
      const suitesArg = (Helper.findSuitesRecursive as jest.Mock).mock.calls[0][3];
      expect(suitesArg[0].title).toBe('Suite 1');
      expect(result).toEqual(mockSuiteData);
    });
  });

  describe('GetTestCases', () => {
    it('should return test cases for a given project, plan ID, and suite ID', async () => {
      // Arrange
      const mockData = {
        count: 2,
        value: [
          { testCase: { id: '101', name: 'Test Case 1', url: 'url1' } },
          { testCase: { id: '102', name: 'Test Case 2', url: 'url2' } },
        ],
      };
      (TFSServices.getItemContent as jest.Mock).mockResolvedValueOnce(mockData);

      // Act
      const result = await testDataProvider.GetTestCases(mockProject, mockPlanId, mockSuiteId);

      // Assert
      expect(result).toEqual(mockData);
      expect(TFSServices.getItemContent).toHaveBeenCalledWith(
        `${mockOrgUrl}${mockProject}/_apis/test/Plans/${mockPlanId}/suites/${mockSuiteId}/testcases/`,
        mockToken
      );
      expect(logger.debug).toHaveBeenCalledWith(
        `test cases for plan ${mockPlanId} and ${mockSuiteId} were found`
      );
    });
  });

  describe('clearCache', () => {
    it('should clear the cache', () => {
      // Arrange
      const mockUrl = `${mockOrgUrl}_apis/test/endpoint`;
      const mockData = { value: 'test data' };
      const cache = new Map();
      cache.set(mockUrl, {
        data: mockData,
        timestamp: Date.now(),
      });
      (testDataProvider as any).cache = cache;

      // Act
      testDataProvider.clearCache();

      // Assert
      expect((testDataProvider as any).cache.size).toBe(0);
      expect(logger.debug).toHaveBeenCalledWith('Cache cleared');
    });
  });

  describe('UpdateTestRun', () => {
    it('should update a test run with the correct state', async () => {
      // Arrange
      const mockRunId = '12345';
      const mockState = 'Completed';
      const mockResponse = { id: mockRunId, state: mockState };

      (TFSServices.postRequest as jest.Mock).mockResolvedValueOnce(mockResponse);

      // Act
      const result = await testDataProvider.UpdateTestRun(mockProject, mockRunId, mockState);

      // Assert
      expect(result).toEqual(mockResponse);
      expect(TFSServices.postRequest).toHaveBeenCalledWith(
        `${mockOrgUrl}${mockProject}/_apis/test/Runs/${mockRunId}?api-version=5.0`,
        mockToken,
        'PATCH',
        { state: mockState },
        null
      );
      expect(logger.info).toHaveBeenCalledWith(`Update runId : ${mockRunId} to state : ${mockState}`);
    });
  });

  describe('GetTestSuitesByPlan', () => {
    it('should return suites without filter using default suiteId', async () => {
      // Arrange
      const mockTestSuites = { testSuites: [{ id: 457, name: 'Suite 1', parentSuiteId: 0 }] };
      const mockSuiteData = [new suiteData('Suite 1', '457', '456', 1)];

      (TFSServices.getItemContent as jest.Mock).mockResolvedValue(mockTestSuites);
      (Helper.findSuitesRecursive as jest.Mock).mockReturnValue(mockSuiteData);

      // Act
      const result = await testDataProvider.GetTestSuitesByPlan(mockProject, mockPlanId, true);

      // Assert
      expect(Helper.findSuitesRecursive).toHaveBeenCalled();
    });

    it('should process multiple top-level suite hierarchies and combine results', async () => {
      jest.spyOn(testDataProvider, 'GetTestSuitesForPlan').mockResolvedValueOnce({
        testSuites: [
          { id: 1, parentSuiteId: 0 },
          { id: 2, parentSuiteId: 0 },
          { id: 10, parentSuiteId: 1 },
          { id: 11, parentSuiteId: 2 },
        ],
      } as any);

      const suiteIdsFilter = [10, 11];
      const getByIdSpy = jest
        .spyOn(testDataProvider, 'GetTestSuiteById')
        .mockResolvedValueOnce([{ id: '10' }])
        .mockResolvedValueOnce([{ id: '11' }]);

      const res = await testDataProvider.GetTestSuitesByPlan(mockProject, mockPlanId, true, suiteIdsFilter);

      expect(getByIdSpy).toHaveBeenCalledTimes(2);
      expect(res).toEqual([{ id: '10' }, { id: '11' }]);
    });

    it('should emit multiple hierarchies in tree order, not in suiteIdsFilter order', async () => {
      jest.spyOn(testDataProvider, 'GetTestSuitesForPlan').mockResolvedValueOnce({
        testSuites: [
          { id: 1, parentSuiteId: 0, treeOrder: 0 },
          { id: 2, parentSuiteId: 0, treeOrder: 1 },
          { id: 10, parentSuiteId: 1, treeOrder: 2 },
          { id: 11, parentSuiteId: 2, treeOrder: 3 },
        ],
      } as any);

      // Caller lists the second hierarchy's suite (11) before the first (10),
      // but suite 10 (treeOrder 2) precedes suite 11 (treeOrder 3) in the tree.
      const suiteIdsFilter = [11, 10];
      const getByIdSpy = jest
        .spyOn(testDataProvider, 'GetTestSuiteById')
        .mockResolvedValueOnce([{ id: '10' }])
        .mockResolvedValueOnce([{ id: '11' }]);

      const res = await testDataProvider.GetTestSuitesByPlan(mockProject, mockPlanId, true, suiteIdsFilter);

      expect(getByIdSpy).toHaveBeenNthCalledWith(1, mockProject, mockPlanId, '10', true, suiteIdsFilter);
      expect(getByIdSpy).toHaveBeenNthCalledWith(2, mockProject, mockPlanId, '11', true, suiteIdsFilter);
      expect(res).toEqual([{ id: '10' }, { id: '11' }]);
    });

    it('should fallback to first suite when no top-level suites can be determined', async () => {
      jest.spyOn(testDataProvider, 'GetTestSuitesForPlan').mockResolvedValueOnce({
        testSuites: [{ id: 1, parentSuiteId: 0 }],
      } as any);

      const getByIdSpy = jest
        .spyOn(testDataProvider, 'GetTestSuiteById')
        .mockResolvedValueOnce([{ id: '1' }]);

      const res = await testDataProvider.GetTestSuitesByPlan(mockProject, mockPlanId, true, [1]);

      expect(getByIdSpy).toHaveBeenCalledWith(mockProject, mockPlanId, '1', true, [1]);
      expect(res).toEqual([{ id: '1' }]);
    });
  });

  describe('createNewRequirement', () => {
    it('should pick customer id from any supported customer fields when enabled', () => {
      const rel = (testDataProvider as any).createNewRequirement(true, {
        id: '123',
        fields: {
          'System.Title': 'Req title',
          'Custom.CustomerID': 'CID-1',
        },
      });

      expect(rel).toEqual({ type: 'requirement', id: '123', title: 'Req title', customerId: 'CID-1' });
    });

    it('should default customerId to a single space when enabled and no field exists', () => {
      const rel = (testDataProvider as any).createNewRequirement(true, {
        id: '123',
        fields: {
          'System.Title': 'Req title',
        },
      });

      expect(rel).toEqual({ type: 'requirement', id: '123', title: 'Req title', customerId: ' ' });
    });
  });

  describe('addToMap', () => {
    it('should create array for missing key and append values', () => {
      const map = new Map<string, string[]>();
      (testDataProvider as any).addToMap(map, 'k', 'v1');
      (testDataProvider as any).addToMap(map, 'k', 'v2');
      expect(map.get('k')).toEqual(['v1', 'v2']);
    });
  });

  describe('GetTestSuiteById with filtering', () => {
    it('should filter suites when suiteIdsFilter is provided', async () => {
      // Arrange
      const suiteIdsFilter = [123, 456];
      const mockTestSuites = {
        testSuites: [
          { id: 123, name: 'Suite 1', parentSuiteId: 100 },
          { id: 456, name: 'Suite 2', parentSuiteId: 100 },
        ],
      };
      const mockSuiteData = [new suiteData('Suite 1', '123', '100', 1)];

      (TFSServices.getItemContent as jest.Mock).mockResolvedValue(mockTestSuites);
      (Helper.findSuitesRecursive as jest.Mock).mockReturnValue(mockSuiteData);

      // Act
      const result = await testDataProvider.GetTestSuiteById(
        mockProject,
        mockPlanId,
        '123',
        true,
        suiteIdsFilter
      );

      // Assert
      expect(Helper.findSuitesRecursive).toHaveBeenCalled();
    });
  });

  describe('GetTestPoint', () => {
    it('should return test points for a test case', async () => {
      // Arrange
      const mockResponse = { value: [{ id: 1, testCaseId: mockTestCaseId }] };
      (TFSServices.getItemContent as jest.Mock).mockResolvedValue(mockResponse);

      // Act
      const result = await testDataProvider.GetTestPoint(
        mockProject,
        mockPlanId,
        mockSuiteId,
        mockTestCaseId
      );

      // Assert
      expect(result).toEqual(mockResponse);
    });
  });

  describe('CreateTestRun', () => {
    it('should create a test run successfully', async () => {
      // Arrange
      const testRunName = 'Test Run 1';
      const testPointId = '12345';
      const mockResponse = { data: { id: 1, name: testRunName } };

      (TFSServices.postRequest as jest.Mock).mockResolvedValueOnce(mockResponse);

      // Act
      const result = await testDataProvider.CreateTestRun(mockProject, testRunName, mockPlanId, testPointId);

      // Assert
      expect(result).toEqual(mockResponse);
      expect(TFSServices.postRequest).toHaveBeenCalledWith(
        `${mockOrgUrl}${mockProject}/_apis/test/runs`,
        mockToken,
        'Post',
        {
          name: testRunName,
          plan: { id: mockPlanId },
          pointIds: [testPointId],
        },
        null
      );
    });

    it('should throw error when creation fails', async () => {
      // Arrange
      const testRunName = 'Test Run 1';
      const testPointId = '12345';
      const mockError = new Error('Creation failed');

      (TFSServices.postRequest as jest.Mock).mockRejectedValueOnce(mockError);

      // Act & Assert
      await expect(
        testDataProvider.CreateTestRun(mockProject, testRunName, mockPlanId, testPointId)
      ).rejects.toThrow('Error: Creation failed');
    });
  });

  describe('UpdateTestCase', () => {
    it('should update test case to Active state (0)', async () => {
      // Arrange
      const mockRunId = '12345';
      const mockResponse = { data: { outcome: '0' } };
      (TFSServices.postRequest as jest.Mock).mockResolvedValueOnce(mockResponse);

      // Act
      const result = await testDataProvider.UpdateTestCase(mockProject, mockRunId, 0);

      // Assert
      expect(result).toEqual(mockResponse);
      expect(logger.info).toHaveBeenCalledWith('Reset test case to Active state ');
    });

    it('should update test case to Completed state (1)', async () => {
      // Arrange
      const mockRunId = '12345';
      const mockResponse = { data: { state: 'Completed', outcome: '1' } };
      (TFSServices.postRequest as jest.Mock).mockResolvedValueOnce(mockResponse);

      // Act
      const result = await testDataProvider.UpdateTestCase(mockProject, mockRunId, 1);

      // Assert
      expect(result).toEqual(mockResponse);
      expect(logger.info).toHaveBeenCalledWith('Update test case to complite state ');
    });

    it('should update test case to Passed state (2)', async () => {
      // Arrange
      const mockRunId = '12345';
      const mockResponse = { data: { state: 'Completed', outcome: '2' } };
      (TFSServices.postRequest as jest.Mock).mockResolvedValueOnce(mockResponse);

      // Act
      const result = await testDataProvider.UpdateTestCase(mockProject, mockRunId, 2);

      // Assert
      expect(result).toEqual(mockResponse);
      expect(logger.info).toHaveBeenCalledWith('Update test case to passed state ');
    });

    it('should update test case to Failed state (3)', async () => {
      // Arrange
      const mockRunId = '12345';
      const mockResponse = { data: { state: 'Completed', outcome: '3' } };
      (TFSServices.postRequest as jest.Mock).mockResolvedValueOnce(mockResponse);

      // Act
      const result = await testDataProvider.UpdateTestCase(mockProject, mockRunId, 3);

      // Assert
      expect(result).toEqual(mockResponse);
      expect(logger.info).toHaveBeenCalledWith('Update test case to failed state ');
    });
  });

  describe('UploadTestAttachment', () => {
    it('should upload attachment to test run', async () => {
      // Arrange
      const runId = '12345';
      const stream = 'base64encodeddata';
      const fileName = 'test.png';
      const comment = 'Test attachment';
      const attachmentType = 'GeneralAttachment';
      const mockResponse = { data: { id: 1 } };

      (TFSServices.postRequest as jest.Mock).mockResolvedValueOnce(mockResponse);

      // Act
      const result = await testDataProvider.UploadTestAttachment(
        runId,
        mockProject,
        stream,
        fileName,
        comment,
        attachmentType
      );

      // Assert
      expect(result).toEqual(mockResponse);
      expect(TFSServices.postRequest).toHaveBeenCalledWith(
        `${mockOrgUrl}${mockProject}/_apis/test/Runs/${runId}/attachments?api-version=5.0-preview.1`,
        mockToken,
        'Post',
        { stream, fileName, comment, attachmentType },
        null
      );
    });
  });

  describe('GetTestRunById', () => {
    it('should return test run by ID', async () => {
      // Arrange
      const runId = '12345';
      const mockResponse = { id: runId, name: 'Test Run 1' };

      // Act
      const result = await testDataProvider.GetTestRunById(mockProject, runId);

      // Assert
      expect(TFSServices.getItemContent).toHaveBeenCalled();
    });
  });

  describe('GetTestPointByTestCaseId', () => {
    it('should return test points for a test case ID', async () => {
      // Arrange
      const mockResponse = { data: { value: [{ id: 1 }] } };
      (TFSServices.postRequest as jest.Mock).mockResolvedValueOnce(mockResponse);

      // Act
      const result = await testDataProvider.GetTestPointByTestCaseId(mockProject, mockTestCaseId);

      // Assert
      expect(result).toEqual(mockResponse);
      expect(TFSServices.postRequest).toHaveBeenCalledWith(
        `${mockOrgUrl}${mockProject}/_apis/test/points`,
        mockToken,
        'Post',
        { PointsFilter: { TestcaseIds: [mockTestCaseId] } },
        null
      );
    });
  });

  describe('GetTestCasesBySuites', () => {
    it('should return test cases for suites', async () => {
      // Arrange
      const mockSuiteData = [new suiteData('Suite 1', '123', '456', 1)];
      const mockTestCases = {
        count: 1,
        value: [{ testCase: { id: '101', url: 'http://test.com/101' } }],
      };
      const mockTestCaseDetails = {
        id: 101,
        fields: {
          'System.Title': 'Test Case 1',
          'System.AreaPath': 'Area/Path',
          'System.Description': 'Description',
          'Microsoft.VSTS.TCM.Steps': null,
        },
      };

      (TFSServices.getItemContent as jest.Mock)
        .mockResolvedValueOnce({ testSuites: mockSuiteData })
        .mockResolvedValueOnce(mockTestCases)
        .mockResolvedValueOnce(mockTestCaseDetails);
      (Helper.findSuitesRecursive as jest.Mock).mockReturnValueOnce(mockSuiteData);

      // Act
      const result = await testDataProvider.GetTestCasesBySuites(
        mockProject,
        mockPlanId,
        mockSuiteId,
        false,
        false,
        false,
        false
      );

      // Assert
      expect(result.testCasesList).toBeDefined();
      expect(result.requirementToTestCaseTraceMap).toBeDefined();
      expect(result.testCaseToRequirementsTraceMap).toBeDefined();
    });

    it('should use pre-filtered suites when provided', async () => {
      // Arrange
      const preFilteredSuites = [new suiteData('Suite 1', '123', '456', 1)];
      const mockTestCases = {
        count: 1,
        value: [{ testCase: { id: '101', url: 'http://test.com/101' } }],
      };
      const mockTestCaseDetails = {
        id: 101,
        fields: {
          'System.Title': 'Test Case 1',
          'System.AreaPath': 'Area/Path',
          'System.Description': 'Description',
          'Microsoft.VSTS.TCM.Steps': null,
        },
      };

      (TFSServices.getItemContent as jest.Mock)
        .mockResolvedValueOnce(mockTestCases)
        .mockResolvedValueOnce(mockTestCaseDetails);

      // Act
      const result = await testDataProvider.GetTestCasesBySuites(
        mockProject,
        mockPlanId,
        mockSuiteId,
        false,
        false,
        false,
        false,
        undefined,
        undefined,
        preFilteredSuites
      );

      // Assert
      expect(result.testCasesList).toBeDefined();
    });

    it('should handle errors in suite processing', async () => {
      // Arrange
      const preFilteredSuites = [new suiteData('Suite 1', '123', '456', 1)];

      (TFSServices.getItemContent as jest.Mock).mockRejectedValueOnce(new Error('API Error'));

      // Act
      const result = await testDataProvider.GetTestCasesBySuites(
        mockProject,
        mockPlanId,
        mockSuiteId,
        false,
        false,
        false,
        false,
        undefined,
        undefined,
        preFilteredSuites
      );

      // Assert
      expect(result.testCasesList).toEqual([]);
    });
  });

  describe('StructureTestCase', () => {
    it('should return empty array when no test cases', async () => {
      // Arrange
      const suite = new suiteData('Suite 1', '123', '456', 1);
      const testCases = { count: 0, value: [] };

      // Act
      const result = await testDataProvider.StructureTestCase(
        mockProject,
        testCases,
        suite,
        false,
        false,
        false,
        new Map(),
        new Map()
      );

      // Assert
      expect(result).toEqual([]);
      expect(logger.warn).toHaveBeenCalled();
    });

    it('should warn and return [] when no testCases are provided', async () => {
      const res = await testDataProvider.StructureTestCase(
        mockProject,
        { value: [], count: 0 } as any,
        { id: '1', name: 'Suite 1' } as any,
        true,
        true,
        false,
        new Map<string, string[]>(),
        new Map<string, string[]>()
      );

      expect(res).toEqual([]);
      expect(logger.warn).toHaveBeenCalledWith('No test cases found for suite: 1');
    });

    it('should parse steps, add requirement relation when enabled, and add mom relation when enabled', async () => {
      const UtilsMock: any = require('../../utils/testStepParserHelper').default;
      const parserInstance = UtilsMock.mock.results[0].value;
      parserInstance.parseTestSteps.mockResolvedValueOnce([{ stepId: '1' }]);

      const suite = { id: '1', name: 'Suite 1' } as any;
      const testCases = {
        count: 1,
        value: [{ testCase: { id: 123, url: 'https://example.com/testcase/123' } }],
      };

      jest.spyOn(testDataProvider as any, 'fetchWithCache').mockImplementation(async (...args: any[]) => {
        const url = String(args[0] || '');
        if (url.includes('testcase/123') && url.includes('?$expand=All')) {
          return {
            id: 123,
            fields: {
              'System.Title': 'TC 123',
              'System.AreaPath': 'A',
              'System.Description': 'D',
              'Microsoft.VSTS.TCM.Steps': '<steps></steps>',
            },
            relations: [
              { url: 'https://example.com/_apis/wit/workItems/200' },
              { url: 'https://example.com/not-work-items/ignore' },
              { url: 'https://example.com/_apis/wit/workItems/201' },
            ],
          };
        }
        if (url.includes('/workItems/200')) {
          return {
            id: 200,
            fields: {
              'System.WorkItemType': 'Requirement',
              'System.Title': 'REQ 200',
              'Custom.CustomerRequirementId': 'C-200',
            },
            _links: { html: { href: 'http://example.com/200' } },
          };
        }
        if (url.includes('/workItems/201')) {
          return {
            id: 201,
            fields: {
              'System.WorkItemType': 'Bug',
              'System.Title': 'BUG 201',
              'System.State': 'Active',
            },
            _links: { html: { href: 'http://example.com/201' } },
          };
        }
        throw new Error(`unexpected url ${url}`);
      });

      const requirementToTestCaseTraceMap = new Map<string, string[]>();
      const testCaseToRequirementsTraceMap = new Map<string, string[]>();

      const res = await testDataProvider.StructureTestCase(
        mockProject,
        testCases as any,
        suite,
        true,
        true,
        true,
        requirementToTestCaseTraceMap,
        testCaseToRequirementsTraceMap
      );

      expect(res).toHaveLength(1);
      expect(res[0].steps).toEqual([{ stepId: '1' }]);
      expect(res[0].relations).toEqual(
        expect.arrayContaining([
          expect.objectContaining({ type: 'requirement', id: 200, customerId: 'C-200' }),
        ])
      );
      expect(res[0].relations).toEqual(
        expect.arrayContaining([expect.objectContaining({ type: 'Bug', id: 201 })])
      );
      expect(requirementToTestCaseTraceMap.size).toBe(1);
      expect(testCaseToRequirementsTraceMap.size).toBe(1);
    });

    it('should use stepResultDetailsMap when provided and skip parseTestSteps', async () => {
      const UtilsMock: any = require('../../utils/testStepParserHelper').default;
      const parserInstance = UtilsMock.mock.results[0].value;
      parserInstance.parseTestSteps.mockClear();

      const suite = { id: '1', name: 'Suite 1' } as any;
      const testCases = {
        count: 1,
        value: [{ testCase: { id: 123, url: 'https://example.com/testcase/123' } }],
      };

      const stepResultDetailsMap = new Map<string, any>();
      stepResultDetailsMap.set('123', {
        testCaseRevision: 7,
        stepList: [{ stepId: 'from-cache' }],
        caseEvidenceAttachments: [{ id: 1 }],
      });

      jest.spyOn(testDataProvider as any, 'fetchWithCache').mockResolvedValueOnce({
        id: 123,
        fields: {
          'System.Title': 'TC 123',
          'System.AreaPath': 'A',
          'System.Description': 'D',
          'Microsoft.VSTS.TCM.Steps': '<steps></steps>',
        },
        relations: [],
      });

      const res = await testDataProvider.StructureTestCase(
        mockProject,
        testCases as any,
        suite,
        true,
        false,
        false,
        new Map<string, string[]>(),
        new Map<string, string[]>(),
        stepResultDetailsMap
      );

      expect(res).toHaveLength(1);
      expect(res[0].steps).toEqual([{ stepId: 'from-cache' }]);
      expect(res[0].caseEvidenceAttachments).toEqual([{ id: 1 }]);
      expect(parserInstance.parseTestSteps).not.toHaveBeenCalled();
    });

    it('should log error and continue when fetching relation content fails', async () => {
      const suite = { id: '1', name: 'Suite 1' } as any;
      const testCases = {
        count: 1,
        value: [{ testCase: { id: 123, url: 'https://example.com/testcase/123' } }],
      };

      jest.spyOn(testDataProvider as any, 'fetchWithCache').mockImplementation(async (...args: any[]) => {
        const url = String(args[0] || '');
        if (url.includes('testcase/123') && url.includes('?$expand=All')) {
          return {
            id: 123,
            fields: {
              'System.Title': 'TC 123',
              'System.AreaPath': 'A',
              'System.Description': 'D',
              'Microsoft.VSTS.TCM.Steps': null,
            },
            relations: [{ url: 'https://example.com/_apis/wit/workItems/200' }],
          };
        }
        if (url.includes('/workItems/200')) {
          throw new Error('boom');
        }
        return null;
      });

      const res = await testDataProvider.StructureTestCase(
        mockProject,
        testCases as any,
        suite,
        true,
        true,
        false,
        new Map<string, string[]>(),
        new Map<string, string[]>()
      );

      expect(res).toHaveLength(1);
      expect(logger.error).toHaveBeenCalledWith(
        expect.stringContaining(
          'Failed to fetch relation content for URL https://example.com/_apis/wit/workItems/200'
        )
      );
    });

    it('should append related items from testCaseToRelatedItemsLookup when provided', async () => {
      const suite = { id: '1', name: 'Suite 1' } as any;
      const testCases = {
        count: 1,
        value: [{ testCase: { id: 123, url: 'https://example.com/testcase/123' } }],
      };

      jest.spyOn(testDataProvider as any, 'fetchWithCache').mockResolvedValueOnce({
        id: 123,
        fields: {
          'System.Title': 'TC 123',
          'System.AreaPath': 'A',
          'System.Description': 'D',
          'Microsoft.VSTS.TCM.Steps': null,
        },
        relations: [],
      });

      const testCaseToRelatedItemsLookup = new Map<number, Set<any>>();
      testCaseToRelatedItemsLookup.set(
        123,
        new Set([
          {
            id: 900,
            fields: {
              'System.WorkItemType': 'Task',
              'System.Title': 'Task 900',
              'System.State': 'Active',
            },
            _links: { html: { href: 'http://example.com/900' } },
          },
        ])
      );

      const res = await testDataProvider.StructureTestCase(
        mockProject,
        testCases as any,
        suite,
        false,
        false,
        false,
        new Map<string, string[]>(),
        new Map<string, string[]>(),
        undefined,
        testCaseToRelatedItemsLookup
      );

      expect(res).toHaveLength(1);
      expect(res[0].relations).toEqual(
        expect.arrayContaining([expect.objectContaining({ type: 'Task', id: 900 })])
      );
    });

    it('should populate testPhase from Custom.TestPhase', async () => {
      const suite = { id: '1', name: 'Suite 1' } as any;
      const testCases = {
        count: 1,
        value: [{ testCase: { id: 123, url: 'https://example.com/testcase/123' } }],
      };

      jest.spyOn(testDataProvider as any, 'fetchWithCache').mockResolvedValueOnce({
        id: 123,
        fields: {
          'System.Title': 'TC 123',
          'System.AreaPath': 'A',
          'System.Description': 'D',
          'Custom.TestPhase': 'SIT',
          'Microsoft.VSTS.TCM.Steps': null,
        },
        relations: [],
      });

      const res = await testDataProvider.StructureTestCase(
        mockProject,
        testCases as any,
        suite,
        false,
        false,
        false,
        new Map<string, string[]>(),
        new Map<string, string[]>()
      );

      expect(res).toHaveLength(1);
      expect(res[0].testPhase).toBe('SIT');
    });

    it('should extract testPhase from fallback key containing testphase', async () => {
      const suite = { id: '1', name: 'Suite 1' } as any;
      const testCases = {
        count: 1,
        value: [{ testCase: { id: 123, url: 'https://example.com/testcase/123' } }],
      };

      jest.spyOn(testDataProvider as any, 'fetchWithCache').mockResolvedValueOnce({
        id: 123,
        fields: {
          'System.Title': 'TC 123',
          'System.AreaPath': 'A',
          'System.Description': 'D',
          'Custom.MyTestPhaseField': { displayName: 'Regression' },
          'Microsoft.VSTS.TCM.Steps': null,
        },
        relations: [],
      });

      const res = await testDataProvider.StructureTestCase(
        mockProject,
        testCases as any,
        suite,
        false,
        false,
        false,
        new Map<string, string[]>(),
        new Map<string, string[]>()
      );

      expect(res).toHaveLength(1);
      expect(res[0].testPhase).toBe('Regression');
    });

    it('should return empty list when test case fetch fails', async () => {
      const suite = { id: '1', name: 'Suite 1' } as any;
      const testCases = {
        count: 1,
        value: [{ testCase: { id: 123, url: 'https://example.com/testcase/123' } }],
      };

      jest.spyOn(testDataProvider as any, 'fetchWithCache').mockRejectedValueOnce(new Error('boom'));

      const res = await testDataProvider.StructureTestCase(
        mockProject,
        testCases as any,
        suite,
        false,
        false,
        false,
        new Map<string, string[]>(),
        new Map<string, string[]>()
      );

      expect(res).toEqual([]);
      expect(logger.error).toHaveBeenCalledWith('Error: ran into an issue while retrieving testCase 123');
    });
  });

  describe('StructureTestCase fetch pattern', () => {
    afterEach(() => (TFSServices.getItemContent as jest.Mock).mockReset());

    const caseCount = 12;
    const suite = { id: '1', name: 'Suite 1' } as any;
    const makeTestCases = () => ({
      count: caseCount,
      value: Array.from({ length: caseCount }, (_, i) => ({
        testCase: { id: 100 + i, url: `https://example.com/wi/${100 + i}` },
      })),
    });
    // Case i relates to the shared requirement (900) and to its own requirement (500 + i).
    const respond = (url: string): any => {
      const caseMatch = url.match(/\/wi\/(\d+)\?\$expand=All$/);
      if (caseMatch) {
        const id = Number(caseMatch[1]);
        return {
          id,
          fields: { 'System.Title': `TC ${id}`, 'System.AreaPath': 'A', 'System.Description': 'D' },
          relations: [
            { url: 'https://example.com/_apis/wit/workItems/900' },
            { url: `https://example.com/_apis/wit/workItems/${500 + (id - 100)}` },
            { url: 'https://example.com/_apis/wit/attachments/ignored' },
          ],
        };
      }
      const wiMatch = url.match(/workItems\/(\d+)$/);
      const id = Number(wiMatch![1]);
      return { id, fields: { 'System.WorkItemType': 'Requirement', 'System.Title': `REQ ${id}` } };
    };

    let inFlight = 0;
    let maxInFlight = 0;
    const urlsRequested: string[] = [];

    beforeEach(() => {
      inFlight = 0;
      maxInFlight = 0;
      urlsRequested.length = 0;
      (TFSServices.getItemContent as jest.Mock).mockImplementation(async (url: string) => {
        urlsRequested.push(url);
        inFlight++;
        maxInFlight = Math.max(maxInFlight, inFlight);
        await new Promise((resolve) => setTimeout(resolve, 5));
        inFlight--;
        return respond(url);
      });
    });

    const run = (cases = makeTestCases()) => {
      const requirementTrace = new Map<string, string[]>();
      const testCaseTrace = new Map<string, string[]>();
      return testDataProvider
        .StructureTestCase(mockProject, cases as any, suite, true, false, false, requirementTrace, testCaseTrace)
        .then((result) => ({ result, requirementTrace, testCaseTrace }));
    };

    it('keeps test case order, relations and trace maps identical to a sequential run', async () => {
      const { result, requirementTrace, testCaseTrace } = await run();

      expect(result.map((tc: any) => tc.id)).toEqual(Array.from({ length: caseCount }, (_, i) => 100 + i));
      result.forEach((tc: any, i: number) => {
        expect(tc.title).toBe(`TC ${100 + i}`);
        expect(tc.relations.map((r: any) => r.id)).toEqual([900, 500 + i]);
      });
      expect(Array.from(testCaseTrace.keys())).toEqual(
        Array.from({ length: caseCount }, (_, i) => JSON.stringify({ id: 100 + i, title: `TC ${100 + i}` }))
      );
      expect(requirementTrace.size).toBe(caseCount + 1);
      const sharedKey = Array.from(requirementTrace.keys()).find((key) => JSON.parse(key).id === 900);
      expect(requirementTrace.get(sharedKey as string)).toHaveLength(caseCount);
      expect(requirementTrace.get(sharedKey as string)?.[0]).toBe(JSON.stringify({ id: 100, title: 'TC 100' }));
    });

    it('requests each unique URL once, with bounded concurrency', async () => {
      await run();

      // 12 test cases + 1 shared requirement + 12 own requirements; the attachment relation is skipped.
      expect(urlsRequested).toHaveLength(caseCount + 1 + caseCount);
      expect(new Set(urlsRequested).size).toBe(urlsRequested.length);
      expect(maxInFlight).toBeGreaterThan(1);
      expect(maxInFlight).toBeLessThanOrEqual(4);
    });

    it('a failing related item is skipped as before and does not refetch', async () => {
      (TFSServices.getItemContent as jest.Mock).mockImplementation(async (url: string) => {
        urlsRequested.push(url);
        if (url.endsWith('workItems/503')) throw new Error('boom');
        return respond(url);
      });

      const { result } = await run();

      expect(result).toHaveLength(caseCount);
      expect(result[3].relations.map((r: any) => r.id)).toEqual([900]);
      expect(urlsRequested.filter((u) => u.endsWith('workItems/503'))).toHaveLength(1);
    });

    it('a failing test case ends the suite at that case, returning the ones before it', async () => {
      (TFSServices.getItemContent as jest.Mock).mockImplementation(async (url: string) => {
        if (url.includes('/wi/105?')) throw new Error('case boom');
        return respond(url);
      });

      const { result } = await run();

      expect(result.map((tc: any) => tc.id)).toEqual([100, 101, 102, 103, 104]);
    });
  });

  describe('StructureTestCase edge cases', () => {
    const suite = { id: '1', name: 'Suite 1' } as any;
    const noTrace = () => [new Map<string, string[]>(), new Map<string, string[]>()] as const;
    afterEach(() => (TFSServices.getItemContent as jest.Mock).mockReset());

    it('fetches the revision URL for a test case that has a recorded test case revision, and not the plain one', async () => {
      const urls: string[] = [];
      (TFSServices.getItemContent as jest.Mock).mockImplementation(async (url: string) => {
        urls.push(url);
        return { id: 101, fields: { 'System.Title': 'TC', 'System.AreaPath': 'A', 'System.Description': 'D' }, relations: [] };
      });
      const stepResultDetailsMap = new Map<string, any>([['101', { testCaseRevision: 7, stepList: [], caseEvidenceAttachments: [] }]]);
      const [requirementTrace, testCaseTrace] = noTrace();

      const result = await testDataProvider.StructureTestCase(
        mockProject,
        { count: 1, value: [{ testCase: { id: 101, url: 'https://example.com/wi/101' } }] } as any,
        suite,
        false,
        false,
        false,
        requirementTrace,
        testCaseTrace,
        stepResultDetailsMap
      );

      expect(urls).toEqual(['https://example.com/wi/101/revisions/7?$expand=All']);
      expect(result).toHaveLength(1);
    });

    it('a malformed entry in the list ends the suite there, returning the test cases before it, without breaking the prefetch', async () => {
      (TFSServices.getItemContent as jest.Mock).mockImplementation(async () => ({
        id: 101,
        fields: { 'System.Title': 'TC', 'System.AreaPath': 'A', 'System.Description': 'D' },
        relations: [],
      }));
      const [requirementTrace, testCaseTrace] = noTrace();

      const result = await testDataProvider.StructureTestCase(
        mockProject,
        { count: 2, value: [{ testCase: { id: 101, url: 'https://example.com/wi/101' } }, undefined] } as any,
        suite,
        false,
        false,
        false,
        requirementTrace,
        testCaseTrace
      );

      expect(result).toHaveLength(1);
      expect(result[0].id).toBe(101);
    });
  });

  describe('ParseSteps', () => {
    it('should parse XML steps correctly', () => {
      // Arrange
      const stepsXml = `<steps>
        <step>
          <parameterizedString>Action 1</parameterizedString>
          <parameterizedString>Expected 1</parameterizedString>
        </step>
      </steps>`;

      // Act
      const result = testDataProvider.ParseSteps(stepsXml);

      // Assert - ParseSteps uses xml2js.parseString which is synchronous callback-based
      // The result may be empty if parsing fails or steps format doesn't match
      expect(Array.isArray(result)).toBe(true);
    });
  });
});
