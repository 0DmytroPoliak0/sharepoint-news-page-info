import * as React from 'react';
import { getAuthorProfileUrl, type NewsPageData } from './newsPageData';
import styles from './NewsPageInfo.module.scss';

interface NewsPageInfoProps {
  data?: NewsPageData;
  editing: boolean;
  webUrl: string;
}

function editorMessage(data: NewsPageData | undefined): string | undefined {
  if (!data) {
    return 'News Page Info could not read this page. Refresh the page and check access to Site Pages.';
  }
  if (data.missingPageContext) {
    return 'Add News Page Info to an FH news page in Site Pages.';
  }
  if (data.missingFields.length) {
    return `Check that Site Pages has these news columns with the expected types: ${data.missingFields.join(', ')}.`;
  }
  if (data.dateUnavailable) {
    return 'News Page Info could not display the publish date. Check the date in Page details.';
  }
  if (data.categoryUnavailable) {
    return 'News Page Info could not read the category name. Check the term in Page details and access to the site taxonomy list.';
  }
  if (!data.date && !data.authors.length && !data.categories.length) {
    return 'Set the news publish date, author, or category in Page details, then save and refresh the page.';
  }
  return undefined;
}

export function NewsPageInfo({ data, editing, webUrl }: NewsPageInfoProps): React.ReactElement | null {
  const message = editing ? editorMessage(data) : undefined;
  const hasMetadata = data && (data.date || data.authors.length > 0 || data.categories.length > 0);
  if (!hasMetadata && !message) {
    return null;
  }

  return (
    <div className={styles.root}>
      {hasMetadata && data && (
        <div className={styles.metadata}>
          {(data.date || data.authors.length > 0) && (
            <div className={styles.byline}>
              {data.date && <time dateTime={data.date.calendarDate}>{data.date.text}</time>}
              {data.date && data.authors.length > 0 && <span className={styles.separator} aria-hidden="true"> · </span>}
              {data.authors.length > 0 && (
                <span className={styles.author}>
                  Submitted by{' '}
                  {data.authors.map((author, index) => {
                    const profile = getAuthorProfileUrl(webUrl, author);
                    return (
                      <React.Fragment key={`${author.id ?? author.name}-${index}`}>
                        {index > 0 && ', '}
                        {profile ? <a href={profile}>{author.name}</a> : author.name}
                      </React.Fragment>
                    );
                  })}
                </span>
              )}
            </div>
          )}
          {data.categories.length > 0 && <em className={styles.categories}>{data.categories.join(', ')}</em>}
        </div>
      )}
      {message && <p className={styles.editorMessage}>{message}</p>}
    </div>
  );
}
