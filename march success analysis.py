#!/usr/bin/env python
# coding: utf-8

# In[1]:


import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns


# In[2]:


df=pd.read_csv('March_transactions.csv')


# In[3]:


df.head()


# In[4]:


df.tail()


# In[5]:


df.columns


# In[6]:


df['reversal_status'].value_counts()


# In[7]:


status_counts = df['transaction_status'].value_counts()
print("Transaction Status Counts:\n", status_counts)


# In[8]:


total_txn = len(df)
success_count =df[df['transaction_status'].str.upper() == 'SUCCESS'].shape[0]
failed_count = df[df['transaction_status'].str.upper() == 'FAILED'].shape[0]
reversed_count = df[df['reversal_status'].str.upper() == 'REVERSED'].shape[0]

success_rate = success_count / total_txn * 100
failed_rate = failed_count / total_txn * 100
reversal_rate = reversed_count / total_txn * 100

print(f"Success Rate: {success_rate:.3f}%")
print(f"Failed Rate: {failed_rate:.3f}%")
print(f"Reversal Rate: {reversal_rate:.3f}%")
print("Total transactions:", total_txn)


# In[9]:


daily_total = df.groupby('transaction_date').size().reset_index(name='total_transactions')


# In[10]:


daily_failed = df[df['transaction_status'] == 'FAILED'] \
                .groupby('transaction_date') \
                .size() \
                .reset_index(name='failed_transactions')


# In[11]:


daily_summary = pd.merge(daily_total, daily_failed, on='transaction_date', how='left')
daily_summary['failed_transactions'] = daily_summary['failed_transactions'].fillna(0)


# In[12]:


daily_summary['failure_rate_%'] = (
    daily_summary['failed_transactions'] /
    daily_summary['total_transactions']
) * 100


# In[13]:


daily_summary = daily_summary.sort_values('transaction_date')
daily_summary.head(38)


# In[14]:


daily_summary.to_excel('march_daily_failure_rates.xlsx', index=False)


# In[15]:


failed_accounts_df = df[df['transaction_status'].str.upper() == 'FAILED'].copy()

columns_to_export = [
    'transaction_date', 'account_number', 'account_name', 'debit',
    'from_channel', 'to_channel', 'provider',
    'transaction_status', 'reversal_status', 'product_type', 'transaction_type'
]

failed_accounts_report = failed_accounts_df[columns_to_export]

failed_accounts_report.to_excel('March_failed_transaction_accounts.xlsx', index=False)
print("March failed accounts exported successfully to March_failed_accounts.xlsx")


# In[16]:


with pd.ExcelWriter('March_failed_transactions_daily.xlsx') as writer:

    for day, data in failed_accounts_df.groupby('transaction_date'):
        data = data.sort_values('account_number')
        sheet_name = str(day)

        data.to_excel(writer, sheet_name=sheet_name[:31], index=False)


# In[17]:


df['initiation_time'] = pd.to_datetime(df['initiation_time'], errors='coerce')


# In[18]:


df['hour'] = df['initiation_time'].dt.hour


# In[19]:


hourly_volume = df.groupby('hour').size().reset_index(name='transactions')
hourly_volume = hourly_volume.sort_values('hour')

hourly_volume


# In[20]:


hourly_summary = df.groupby([df['initiation_time'].dt.date, 'hour']).agg(
    total_transactions=('transaction_status', 'count'),
    failed_transactions=('transaction_status', lambda x: (x.str.upper() == 'FAILED').sum())
).reset_index()

hourly_summary['failure_rate_%'] = (hourly_summary['failed_transactions'] / hourly_summary['total_transactions']) * 100

hourly_summary.rename(columns={'transaction_date': 'date'}, inplace=True)

hourly_summary.head(10)


# In[21]:


hourly_summary = df.groupby('hour').agg(
    total_transactions=('transaction_status', 'count'),
    failed_transactions=('transaction_status', lambda x: (x.str.upper() == 'FAILED').sum())
).reset_index()


# In[22]:


hourly_summary['failure_rate_%'] = (
    hourly_summary['failed_transactions'] /
    hourly_summary['total_transactions']
) * 100


# In[23]:


hourly_summary = hourly_summary.sort_values('hour')


# In[24]:


hourly_summary


# In[25]:


df['revenue'] = df['charge_amount'].fillna(0) + df['collection_charge_amount'].fillna(0)


# In[26]:


df['revenue'].sum()


# In[27]:


df.groupby('transaction_status')['revenue'].sum()


# In[28]:


total_txn = len(df)

success_rate = (df['transaction_status'] == 'SUCCESS').sum() / total_txn * 100
failed_rate = (df['transaction_status'] == 'FAILED').sum() / total_txn * 100
processing_rate = (df['transaction_status'] == 'PROCESSING').sum() / total_txn * 100


# In[29]:


daily_txn = df.groupby('transaction_date').size().reset_index(name='transactions')


# In[30]:


daily_txn


# In[31]:


channel_failure = df[df['transaction_status'] == 'FAILED'] \
    .groupby('to_channel') \
    .size() \
    .reset_index(name='failed_transactions') \
    .sort_values(by='failed_transactions', ascending=False)

channel_failure


# In[32]:


channel_total = df.groupby('to_channel').size().reset_index(name='total_transactions')

channel_analysis = channel_total.merge(channel_failure, on='to_channel', how='left')
channel_analysis['failed_transactions'] = channel_analysis['failed_transactions'].fillna(0)

channel_analysis['failure_rate_%'] = (
    channel_analysis['failed_transactions'] /
    channel_analysis['total_transactions'] * 100
)

channel_analysis.sort_values(by='failure_rate_%', ascending=False)


# In[ ]:




