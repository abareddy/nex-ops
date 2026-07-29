import * as React from 'react';
import ContentFrame from './ContentFrame';
import UnderConstructionView from '../pages/UnderConstructionView';

export type ViewMode = 'home' | 'iframe' | 'under-construction' | 'org-chart' | 'news';

export interface IContentRouterProps {
  viewMode      : ViewMode;
  contentUrl    : string | null;
  pageLabel?    : string;
  onBackHome    : () => void;
  homeContent   : React.ReactNode;
  orgChartContent?: React.ReactNode;
  newsContent?  : React.ReactNode;
}

const ContentRouter: React.FC<IContentRouterProps> = ({
  viewMode,
  contentUrl,
  pageLabel,
  onBackHome,
  homeContent,
  orgChartContent,
  newsContent,
}) => {
  if (viewMode === 'home') {
    return <>{homeContent}</>;
  }

  if (viewMode === 'org-chart' && orgChartContent) {
    return <>{orgChartContent}</>;
  }

  if (viewMode === 'news' && newsContent) {
    return <>{newsContent}</>;
  }

  if (viewMode === 'iframe' && contentUrl) {
    return (
      <ContentFrame
        url={contentUrl}
        title={pageLabel}
        onOpenInTab={() => window.open(contentUrl, '_blank', 'noopener,noreferrer')}
      />
    );
  }

  return <UnderConstructionView onBack={onBackHome} pageLabel={pageLabel} />;
};

export default ContentRouter;
