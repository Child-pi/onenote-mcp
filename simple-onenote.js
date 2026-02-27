import {
  getStoredAccessToken,
  createGraphClient
} from './utils.js';

async function listNotebooks() {
  try {
    const accessToken = getStoredAccessToken();
    if (!accessToken) {
      console.error('Access token not found. Please authenticate first.');
      return;
    }

    // Create Microsoft Graph client
    const client = createGraphClient(accessToken);

    // Get notebooks
    console.log('Fetching notebooks...');
    const response = await client.api('/me/onenote/notebooks').get();
    
    console.log('\nYour OneNote Notebooks:');
    console.log('=======================');
    
    if (response.value.length === 0) {
      console.log('No notebooks found.');
    } else {
      response.value.forEach((notebook, index) => {
        console.log(`${index + 1}. ${notebook.displayName}`);
      });
    }

  } catch (error) {
    console.error('Error listing notebooks:', error);
  }
}

// Run the function
listNotebooks(); 