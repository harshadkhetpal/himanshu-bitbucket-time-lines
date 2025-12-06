# Bitbucket Pipeline Analyzer

A comprehensive Python tool to analyze Bitbucket pipelines, extract timing information, identify who ran them, calculate durations, and generate detailed Excel reports.

## Features

- ✅ Fetches all pipelines from all repositories in a Bitbucket workspace
- ✅ Extracts comprehensive pipeline details:
  - Duration and timing information
  - Who triggered/ran each pipeline
  - Pipeline state and results
  - Trigger types and targets
  - Commit information
  - Step counts
- ✅ Generates detailed Excel report with multiple sheets:
  - **Pipeline Details**: Complete data for all pipelines
  - **Summary**: High-level statistics and top users/repositories
  - **Statistics**: Detailed breakdowns by result, state, trigger type, and duration
- ✅ Creates text report with recommendations
- ✅ Provides actionable insights and recommendations

## Prerequisites

- **Python 3.7 or higher** (Python 3.8+ recommended)
- **pip** (Python package installer)
- **Bitbucket Account** with:
  - Access to the workspace you want to analyze
  - An App Password with read permissions for repositories and pipelines

### Creating a Bitbucket App Password

1. Log in to your Bitbucket account
2. Go to **Personal Settings** → **App Passwords**
3. Click **Create app password**
4. Give it a label (e.g., "Pipeline Analyzer")
5. Select permissions:
   - ✅ **Repositories: Read**
   - ✅ **Pipelines: Read**
6. Click **Create**
7. **Copy the generated password** (you won't be able to see it again!)

## Installation

### Step 1: Clone or Download the Project

```bash
cd /path/to/your/directory
# If using git:
git clone <repository-url>
cd himanshu-bitbucket-time-lines
```

### Step 2: Create a Virtual Environment (Recommended)

Creating a virtual environment isolates the project dependencies:

**On macOS/Linux:**
```bash
python3 -m venv venv
source venv/bin/activate
```

**On Windows:**
```bash
python -m venv venv
venv\Scripts\activate
```

You should see `(venv)` in your terminal prompt, indicating the virtual environment is active.

### Step 3: Install Dependencies

With the virtual environment activated:

```bash
pip install --upgrade pip
pip install -r requirements.txt
```

This will install:
- `requests` - For making HTTP requests to Bitbucket API
- `pandas` - For data manipulation and analysis
- `openpyxl` - For creating Excel files

### Step 4: Verify Installation

```bash
python3 --version  # Should show Python 3.7+
pip list | grep -E "(requests|pandas|openpyxl)"  # Should show all three packages
```

## Configuration

You have two options for configuring credentials:

### Option 1: Edit Script Directly (Quick Start)

Edit the configuration variables at the top of `bitbucket_pipeline_analyzer.py`:

```python
USERNAME = "Raj9716"
APP_PASSWORD = "ATBBYNvzeCtaCLW27sDc3Ha734pk0597D109"
WORKSPACE = "kreatetech"
```

Replace with your actual values:
- `USERNAME`: Your Bitbucket username
- `APP_PASSWORD`: The app password you created
- `WORKSPACE`: Your Bitbucket workspace slug (found in workspace URL)

### Option 2: Use Environment Variables (Recommended for Security)

Set environment variables before running the script:

**On macOS/Linux:**
```bash
export BITBUCKET_USERNAME="Raj9716"
export BITBUCKET_APP_PASSWORD="your_app_password_here"
export BITBUCKET_WORKSPACE="kreatetech"
```

**On Windows (Command Prompt):**
```cmd
set BITBUCKET_USERNAME=Raj9716
set BITBUCKET_APP_PASSWORD=your_app_password_here
set BITBUCKET_WORKSPACE=kreatetech
```

**On Windows (PowerShell):**
```powershell
$env:BITBUCKET_USERNAME="Raj9716"
$env:BITBUCKET_APP_PASSWORD="your_app_password_here"
$env:BITBUCKET_WORKSPACE="kreatetech"
```

The script will automatically use environment variables if they're set, falling back to hardcoded values if not.

## Usage

### Basic Usage

With virtual environment activated and credentials configured:

```bash
python3 bitbucket_pipeline_analyzer.py
```

Or simply:

```bash
python bitbucket_pipeline_analyzer.py
```

### What Happens During Execution

The script will:

1. **Connect to Bitbucket API** using your credentials
2. **Fetch all repositories** in the specified workspace
3. **For each repository:**
   - Retrieve all pipelines
   - Fetch detailed pipeline information
   - Extract step information
   - Calculate durations and timing
4. **Process and analyze** all collected data
5. **Generate output files:**
   - `bitbucket_pipelines_report.xlsx` - Comprehensive Excel report
   - `bitbucket_pipelines_report.txt` - Text summary with recommendations

### Progress Output

You'll see progress updates like:

```
================================================================================
Bitbucket Pipeline Analyzer
================================================================================
Fetching repositories from workspace: kreatetech
  Found 5 repositories so far...
Total repositories found: 12

[1/12] Fetching pipelines for: my-repo (my-repo)
  Found 45 pipelines

[2/12] Fetching pipelines for: another-repo (another-repo)
  Found 23 pipelines
...
```

### Limiting Repositories (For Testing)

To test with a smaller subset, edit the `main()` function in the script:

```python
def main():
    analyzer = BitbucketPipelineAnalyzer(USERNAME, APP_PASSWORD, WORKSPACE)
    
    # Process only first 5 repositories (for testing)
    analyzer.run(limit_repos=5)
```

Or modify the script to accept command-line arguments (advanced).

## Output Files

After successful execution, you'll find two output files in the project directory:

### Excel Report (`bitbucket_pipelines_report.xlsx`)

A comprehensive Excel workbook with three sheets:

#### Sheet 1: Pipeline Details

Complete dataset with all pipeline information. Columns include:

| Column | Description |
|--------|-------------|
| Pipeline UUID | Unique identifier for the pipeline |
| Build Number | Sequential build number |
| Repository | Repository name |
| Repository Slug | Repository slug identifier |
| Repository Full Name | Full repository path |
| State | Current state (IN_PROGRESS, COMPLETED, etc.) |
| Result | Final result (SUCCESSFUL, FAILED, STOPPED, etc.) |
| Created On | Timestamp when pipeline was created |
| Completed On | Timestamp when pipeline completed |
| Duration (seconds) | Duration in seconds (numeric) |
| Duration (formatted) | Human-readable duration (e.g., "5m 23s") |
| Triggered By | Display name of user who triggered it |
| Triggered By Username | Username of the triggerer |
| Trigger Type | How it was triggered (PUSH, MANUAL, etc.) |
| Target Type | Type of target (BRANCH, TAG, etc.) |
| Target Name | Name of branch/tag |
| Commit Hash | Short commit hash (first 8 characters) |
| Step Count | Number of steps in the pipeline |
| Created Date | Date portion of creation time |
| Created Time | Time portion of creation time |

**Features:**
- Frozen header row for easy scrolling
- Auto-sized columns
- Formatted date/time cells
- Sortable and filterable data

#### Sheet 2: Summary

High-level overview with key metrics:

- **Total Pipelines**: Count of all pipelines analyzed
- **Success Metrics**: 
  - Successful pipelines count
  - Failed pipelines count
  - Stopped pipelines count
  - In Progress pipelines count
  - Success rate percentage
- **Duration Statistics**:
  - Average duration
  - Maximum duration
  - Minimum duration
- **Top 10 Users**: Users who triggered the most pipelines
- **Top 10 Repositories**: Repositories with the most pipelines

#### Sheet 3: Statistics

Detailed statistical breakdowns:

- **Pipeline Results Distribution**: Count by result type (SUCCESSFUL, FAILED, etc.)
- **Pipeline States Distribution**: Count by state (COMPLETED, IN_PROGRESS, etc.)
- **Trigger Types Distribution**: Count by trigger type (PUSH, MANUAL, SCHEDULE, etc.)
- **Duration Statistics**: 
  - Mean (average)
  - Median
  - Standard deviation
  - Minimum
  - Maximum

### Text Report (`bitbucket_pipelines_report.txt`)

A human-readable text summary that includes:

1. **Header Information**:
   - Generation timestamp
   - Workspace name

2. **Summary Statistics**:
   - Total pipeline count
   - Breakdown by result (with percentages)
   - In-progress count

3. **Duration Analysis**:
   - Average, maximum, and minimum durations

4. **Top Users**: 
   - Top 10 users ranked by pipeline count

5. **Top Repositories**:
   - Top 10 repositories ranked by pipeline count

6. **Recommendations**:
   - Automated suggestions based on analysis
   - Warnings about high failure rates
   - Optimization suggestions
   - Issues detected (stuck pipelines, etc.)

**Example Recommendations:**
- "High failure rate (15.23%). Review failed pipelines to identify common issues."
- "Some pipelines take over 1 hour. Consider optimizing build steps."
- "5 pipelines are missing completion time. These may be stuck or still running."

## Recommendations Generated

The tool automatically generates recommendations based on:

- **High Failure Rates**: Alerts when failure rate exceeds 10%
- **Long-Running Pipelines**: Warns about pipelines taking over 1 hour
- **Missing Completion Times**: Identifies potentially stuck pipelines
- **Uneven Distribution**: Highlights repositories with significantly different activity levels

## Rate Limiting

The script includes built-in rate limiting to respect Bitbucket API limits:
- **0.5 second delay** between API pages
- **1 second delay** between repositories
- Automatic retry handling for rate limit errors

This ensures the script won't overwhelm Bitbucket's API, but may increase total execution time for large workspaces.

## Execution Time

Expected execution times:
- **Small workspace** (< 10 repos, < 100 pipelines): 2-5 minutes
- **Medium workspace** (10-50 repos, 100-1000 pipelines): 5-15 minutes
- **Large workspace** (50+ repos, 1000+ pipelines): 15-60+ minutes

Time depends on:
- Number of repositories
- Number of pipelines per repository
- Network speed
- Bitbucket API response times

## Limitations

- **Processing Time**: Large workspaces may take significant time to process
- **API Rate Limits**: Bitbucket API has rate limits (handled automatically)
- **Incomplete Data**: Some pipelines may not have completion times if:
  - Still running
  - Were cancelled before completion
  - Failed to start
- **Historical Data**: Only retrieves pipelines available through API (may have limits)
- **Memory Usage**: Very large datasets may require significant RAM

## Troubleshooting

### Common Issues and Solutions

#### 1. Authentication Errors

**Error**: `401 Unauthorized` or `403 Forbidden`

**Solutions**:
- Verify your `APP_PASSWORD` is correct (no extra spaces)
- Ensure the app password has required permissions:
  - ✅ Repositories: Read
  - ✅ Pipelines: Read
- Check that your username is correct
- Try creating a new app password

#### 2. No Pipelines Found

**Error**: Script runs but finds 0 pipelines

**Check**:
- Workspace name is correct (check Bitbucket URL: `bitbucket.org/{workspace}/`)
- Repositories have pipelines enabled
- Your credentials have access to the workspace
- Repositories actually have pipeline runs

**Debug**: Add print statements or check API response manually:
```bash
curl -u USERNAME:APP_PASSWORD https://api.bitbucket.org/2.0/repositories/WORKSPACE/
```

#### 3. Module Not Found Errors

**Error**: `ModuleNotFoundError: No module named 'requests'`

**Solution**: Ensure virtual environment is activated and dependencies are installed:
```bash
source venv/bin/activate  # or venv\Scripts\activate on Windows
pip install -r requirements.txt
```

#### 4. Memory Issues

**Error**: Script crashes or runs out of memory

**Solutions**:
- Limit number of repositories processed:
  ```python
  analyzer.run(limit_repos=10)
  ```
- Process repositories in batches
- Close other applications to free memory

#### 5. Network/Connection Errors

**Error**: `ConnectionError` or `Timeout`

**Solutions**:
- Check internet connection
- Verify Bitbucket API is accessible
- Increase timeout in script (if needed)
- Check firewall/proxy settings

#### 6. Excel File Won't Open

**Error**: Excel file is corrupted or won't open

**Solutions**:
- Ensure script completed successfully (check for errors)
- Verify `openpyxl` is installed: `pip install openpyxl`
- Try opening with different Excel version
- Check file permissions

#### 7. Empty Excel File

**Error**: Excel file created but contains no data

**Solutions**:
- Check that pipelines were actually fetched (look at console output)
- Verify repositories have pipelines
- Check for errors in console output
- Ensure script completed without interruption

### Debug Mode

To see more detailed output, you can modify the script to add debug prints or use Python's logging:

```python
import logging
logging.basicConfig(level=logging.DEBUG)
```

### Getting Help

If issues persist:
1. Check the console output for specific error messages
2. Verify all prerequisites are met
3. Test API access manually using curl or Postman
4. Review Bitbucket API documentation: https://developer.atlassian.com/bitbucket/api/2/reference/

## Examples

### Example 1: Basic Analysis

```bash
# Activate virtual environment
source venv/bin/activate

# Set credentials (or edit script)
export BITBUCKET_USERNAME="your_username"
export BITBUCKET_APP_PASSWORD="your_app_password"
export BITBUCKET_WORKSPACE="your_workspace"

# Run analysis
python3 bitbucket_pipeline_analyzer.py
```

### Example 2: Limited Repository Analysis

Edit `bitbucket_pipeline_analyzer.py`:

```python
def main():
    analyzer = BitbucketPipelineAnalyzer(USERNAME, APP_PASSWORD, WORKSPACE)
    
    # Process only first 5 repositories (for testing)
    analyzer.run(limit_repos=5)
```

### Example 3: Custom Output Filename

Modify the script to change output filenames:

```python
# In create_excel_report method
self.create_excel_report(df, filename='custom_report.xlsx')

# In generate_text_report method
self.generate_text_report(df, filename='custom_report.txt')
```

## Best Practices

1. **Use Environment Variables**: Never hardcode credentials in production
2. **Regular Analysis**: Run periodically to track trends over time
3. **Version Control**: Don't commit credentials or output files (use `.gitignore`)
4. **Backup Reports**: Keep historical reports for comparison
5. **Review Recommendations**: Act on the automated recommendations
6. **Monitor Execution**: For large workspaces, monitor execution time
7. **Test First**: Use `limit_repos` to test before full analysis

## Security Note

⚠️ **CRITICAL SECURITY WARNINGS**:

1. **Never commit credentials** to version control
2. **Use environment variables** for production deployments
3. **Rotate app passwords** regularly
4. **Use minimal permissions** (read-only for this tool)
5. **Don't share** app passwords via insecure channels
6. **Review `.gitignore`** to ensure sensitive files aren't tracked

### Secure Configuration Example

Create a `.env` file (add to `.gitignore`):

```bash
BITBUCKET_USERNAME=your_username
BITBUCKET_APP_PASSWORD=your_app_password
BITBUCKET_WORKSPACE=your_workspace
```

Then use `python-dotenv` to load it:

```python
from dotenv import load_dotenv
load_dotenv()
```

## Additional Resources

- [Bitbucket REST API Documentation](https://developer.atlassian.com/bitbucket/api/2/reference/)
- [Bitbucket Pipelines Documentation](https://support.atlassian.com/bitbucket-cloud/docs/get-started-with-bitbucket-pipelines/)
- [Python Virtual Environments Guide](https://docs.python.org/3/tutorial/venv.html)
- [Pandas Documentation](https://pandas.pydata.org/docs/)
- [OpenPyXL Documentation](https://openpyxl.readthedocs.io/)

## License

This project is provided as-is for internal use.

## Support

For issues or questions:
1. Check the Troubleshooting section above
2. Review console output for error messages
3. Verify all prerequisites are installed
4. Test API access independently

---

**Last Updated**: December 2024

