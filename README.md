⚠️ **NOTE**: The provided code and the Excel add-in only works on Windows. ⚠️
<br/><br/>
# GPT-3.5-turbo and GPT-4 in Excel
This repository contains VBA modules that enable integration of the GPT-3.5-turbo and GPT-4 models into Microsoft Excel, as demonstrated in the accompanying [YouTube video](https://youtu.be/3Z96yLlDim0). The provided VBA code allows you to leverage ChatGPT capabilities directly within Excel, aiding in various data processing and text generation tasks.

> **Updated November 2026:** OpenAI shut down `gpt-4` and `gpt-3.5-turbo` on October 23, 2026, so the model from the video now returns an error. `mChatGPT.bas` now uses `gpt-6-luna`, OpenAI's fast and inexpensive model. To use another model, change the `OPENAI_MODEL` constant at the top of the module ([list of current models](https://developers.openai.com/api/docs/models)). Two settings changed with it: `max_tokens` is now `max_completion_tokens`, and `OPENAI_TEMPERATURE` was replaced by `OPENAI_REASONING_EFFORT`, because current GPT models do not accept a temperature together with reasoning. The system message is now sent with the `developer` role.
>
> Also fixed: the `AI_OUTPUT` sheet is now looked up and created in the same workbook, the active one. Before, the module searched `ThisWorkbook` (`PERSONAL.XLSB` when you store the macro there) but added the sheet to the active workbook, so the second prompt failed with "That name is already taken".
>
> The module checks for the "Microsoft Scripting Runtime" reference by reading `VBProject.References`, which needs "Trust access to the VBA project object model" (File > Options > Trust Center > Trust Center Settings > Macro Settings). If that option is off, the check is now skipped instead of stopping the macro with an error. `JsonConverter` still needs the reference itself.
>
> `Demo_ChatGPT.xlsm` still contains the old module. To get these fixes, delete the `mChatGPT` module in the VBA editor and import the updated `mChatGPT.bas` (VBA editor > File > Import File...). Keep the `JsonConverter` module and the "Microsoft Scripting Runtime" reference.

## MyToolBelt Add-in
If you're looking for a more comprehensive solution, consider trying the [MyToolBelt Add-in](https://pythonandvba.com/mytoolbelt). This Excel add-in also integrates ChatGPT into Excel, alongside additional features and improved error handling to enhance the user experience and streamline tasks.

![AI Companion Demo](assets/ai_companion.png)

### Video Tutorial
[![YouTube Video](https://img.youtube.com/vi/3Z96yLlDim0/0.jpg)](https://youtu.be/3Z96yLlDim0)

## Common Issues and Solutions

### I received an error message regarding an OpenAI request failure with a 401 status code, stating that my API key is incorrect. What should I do? 
![Invalid API Key Error](assets/invalid_api_key.png)

If you encounter a 401 error message indicating an incorrect API key, please follow these steps:

1. Double-check your OpenAI API key: Make sure you have entered the correct API key in the MyToolBelt add-in settings. You can find your API key by logging into your OpenAI account at https://platform.openai.com/account/api-keys
2. Ensure there are no extra spaces or characters: When copying and pasting your API key, make sure you haven’t accidentally included any extra spaces or characters, as this can cause the key to be recognized as invalid.
3. Verify your OpenAI API plan: Ensure that your OpenAI API plan is active and supports the features you are trying to access with the AI Companion.

### I received an error message regarding an OpenAI request failure with a 429 status code, stating that I exceeded my current quota. I'm using the free credits I received when signing up. What should I do?
![Exceed Current Quota Error](assets/exceed_current_quota.png)

If you encounter a 429 error message indicating that you have exceeded your current quota while using the free credits provided upon signing up, please follow these steps:

1. Check your OpenAI API usage: Log into your OpenAI account at https://platform.openai.com/account/api-keys and review your API usage to determine if you have indeed exceeded your allotted quota for the current billing period.
2. Add your billing details: If you have used up your free credits, you will need to add your billing details to your OpenAI account in order to continue using the AI Companion. To do so, visit https://platform.openai.com/billing and enter the required information.

## Learn Excel Automation with Python
If this repo helped you, my [Excel Automation Course](https://pythonandvba.com/excel-automation-course/) teaches the full workflow from zero: Python for Excel users, xlwings, pandas and real projects.

Also check out my other [tools and templates](https://pythonandvba.com/solutions).

## Connect with Me
- **YouTube:** [CodingIsFun](https://youtube.com/c/CodingIsFun)
- **Website:** [PythonAndVBA](https://pythonandvba.com)
- **LinkedIn:** [Sven Bosau](https://www.linkedin.com/in/sven-bosau/)
- **Contact:** [Get in Touch](https://pythonandvba.com/contact)
## Support
If you find this project helpful, consider buying me a coffee. 

[![ko-fi](https://ko-fi.com/img/githubbutton_sm.svg)](https://pythonandvba.com/coffee-donation)
