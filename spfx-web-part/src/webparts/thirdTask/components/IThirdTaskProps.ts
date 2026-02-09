export interface IThirdTaskProps {
  description: string;
  listTitle: string;
  thirdItemTitle: string | null;
  azureFunctionUrl: string;
  functionResult: string | null;
  functionError: string | null;
  isFunctionLoading: boolean;
  isLoading: boolean;
  errorMessage: string | null;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
}
