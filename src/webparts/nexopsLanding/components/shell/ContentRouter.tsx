import * as React from 'react';
import ContentFrame from './ContentFrame';
import UnderConstructionView from '../pages/UnderConstructionView';

export type ViewMode = 'home' | 'iframe' | 'under-construction';

export interface IContentRouterProps {
  viewMode   : ViewMode;
  contentUrl : string | null;
  pageLabel? : string;
  onBackHome : () => void;
  homeContent: React.ReactNode;
}

const ContentRouter: React.FC<IContentRouterProps> = ({
  viewMode,
  contentUrl,
  pageLabel,
  onBackHome,
  homeContent,
}) => {
  if (viewMode === 'home') {
    return <>{homeContent}</>;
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
