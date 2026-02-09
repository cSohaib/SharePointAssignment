import * as React from 'react';
import styles from './ThirdTask.module.scss';
import type { IThirdTaskProps } from './IThirdTaskProps';
import { escape } from '@microsoft/sp-lodash-subset';

export default class ThirdTask extends React.Component<IThirdTaskProps> {
  public render(): React.ReactElement<IThirdTaskProps> {
    const {
      description,
      listTitle,
      thirdItemTitle,
      azureFunctionUrl,
      functionResult,
      functionError,
      isFunctionLoading,
      isLoading,
      errorMessage,
      isDarkTheme,
      environmentMessage,
      hasTeamsContext,
      userDisplayName
    } = this.props;

    return (
      <section className={`${styles.thirdTask} ${hasTeamsContext ? styles.teams : ''}`}>
        <div className={styles.header}>
          <img alt="" src={isDarkTheme ? require('../assets/welcome-dark.png') : require('../assets/welcome-light.png')} className={styles.welcomeImage} />
          <div>
            <h2>Hello, {escape(userDisplayName)}!</h2>
            <div className={styles.environment}>{environmentMessage}</div>
            <div className={styles.description}>Web part description: <strong>{escape(description)}</strong></div>
          </div>
        </div>
        <div className={styles.content}>
          <h3>Third Item From a SharePoint List</h3>
          <div className={styles.meta}>List: <strong>{listTitle ? escape(listTitle) : 'Not set'}</strong></div>
          {isLoading && <div className={styles.status}>Loading the third item...</div>}
          {!isLoading && errorMessage && <div className={styles.error}>Error: {escape(errorMessage)}</div>}
          {!isLoading && !errorMessage && !listTitle && (
            <div className={styles.status}>Set a list title in the property pane to load the third item.</div>
          )}
          {!isLoading && !errorMessage && listTitle && thirdItemTitle && (
            <div className={styles.result}>Third item title: <strong>{escape(thirdItemTitle)}</strong></div>
          )}
          <h3>Azure Function Result</h3>
          <div className={styles.meta}>Function: <strong>{azureFunctionUrl ? escape(azureFunctionUrl) : 'Not set'}</strong></div>
          {isFunctionLoading && <div className={styles.status}>Calling the Azure function...</div>}
          {!isFunctionLoading && functionError && <div className={styles.error}>Error: {escape(functionError)}</div>}
          {!isFunctionLoading && !functionError && !azureFunctionUrl && (
            <div className={styles.status}>Set an Azure Function URL in the property pane to send the third item.</div>
          )}
          {!isFunctionLoading && !functionError && azureFunctionUrl && functionResult !== null && (
            <div className={styles.result}>Function result: <strong>{escape(functionResult)}</strong></div>
          )}
        </div>
      </section>
    );
  }
}
