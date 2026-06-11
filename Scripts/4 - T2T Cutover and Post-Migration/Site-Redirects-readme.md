# Redirect script

Use SharePoint script editor webpart to run the script below. This will redirect users to the new site collection URL.

💡 Automatic redirect is disabled when the >?redirect=0 parameter is detected in the URL. Use this approach to edit the page and not be forcefully redirected.

## Prerequisites


## How to use
1. If you are adding the redirects to SharePoint Online, you must enable custom scripts for that site collection in the SharePoint admin portal. This is a requirement for the Script Editor webpart to be added to the page.
1. Open the target home page in SharePoint.
1. Edit the page and add a new Script Editor webpart.
1. Copy and paste the code below into the Script Editor webpart.
1. Update the variable `redirectUrl` to point to the correct location.
1. Save and publish the page.

```html
<script>
    // Destination URL
    const redirectUrl = 'https://contoso.sharepoint.com/sites/Engineering';

    // Set up the countdown timer
    let secondsLeft = 10;
    
    // Function to check if redirect parameter is set to 0
    function shouldRedirect() {
        // Get the current URL parameters every time this function is called
        const urlParams = new URLSearchParams(window.location.search);
        return !urlParams.has('redirect') || urlParams.get('redirect') !== '0';
    }
    
    // Function to redirect to the target URL
    function redirectToTarget() {
        // Check the current URL parameters again at the time of redirect
        if (shouldRedirect()) {
            // Use window.location.replace to avoid adding to browser history
            window.location.replace(redirectUrl);
        } else {
            console.log("Redirect cancelled due to redirect=0 parameter");
        }
    }   

    
    // Start the countdown when the DOM is fully loaded
    document.addEventListener('DOMContentLoaded', function() {
        const countdownElement = document.getElementById('countdown');
        const redirectMessageElement = document.querySelector('.redirect-message');
        const redirectButton = document.getElementById('redirectButton');
        let countdownInterval;
        
        // Function to update UI for disabled redirect
        function updateUIForDisabledRedirect() {
            countdownElement.textContent = "Disabled";
            countdownElement.style.fontSize = "32px";
            redirectMessageElement.textContent = 
                "Automatic redirect is disabled (redirect=0 parameter detected)";
            redirectButton.textContent = "Go to Dashboard";
        }
        
        // Update the redirect message to use the variable
        redirectMessageElement.textContent = `You will be redirected to ${redirectUrl} in`;
        
        // Initial check - should we start the countdown?
        if (!shouldRedirect()) {
            updateUIForDisabledRedirect();
        } else {
            // Start the countdown
            countdownInterval = setInterval(function() {
                secondsLeft--;
                countdownElement.textContent = secondsLeft;
                
                // Check again if redirect is allowed when countdown reaches zero
                if (secondsLeft <= 0) {
                    clearInterval(countdownInterval);
                    // Check URL params again at time of redirect
                    if (shouldRedirect()) {
                        redirectToTarget();
                    } else {
                        updateUIForDisabledRedirect();
                    }
                }
            }, 1000);
        }
        
        // Set up the redirect button with preventDefault to stop any form submission
        redirectButton.addEventListener('click', function(event) {
            // Prevent default action (form submission or page refresh)
            event.preventDefault();
            
            // Stop the countdown if it's running
            if (countdownInterval) {
                clearInterval(countdownInterval);
            }
            
            // Check URL parameters again at time of button click
            if (shouldRedirect()) {
                redirectToTarget();
            } else {
                console.log("Redirect cancelled due to redirect=0 parameter");
            }
            
            // Return false to prevent any other default behavior
            return false;
        });
    });
</script>

<div class="redirect-container">
    <h2>Redirecting soon...</h2>
    <p class="redirect-message">Preparing redirect...</p>
    <div class="redirect-countdown" id="countdown">10</div>
    <button type="button" class="btn-redirect" id="redirectButton">Redirect Now</button>
</div>

<style>
    .redirect-container {
        text-align: center;
        background-color: #fff;
        padding: 20px;
        border-radius: 8px;
        box-shadow: 0 4px 8px rgba(0, 0, 0, 0.1);
        font-family: Arial, sans-serif;
        max-width: 400px;
        margin: 20px auto;
    }
    
    .redirect-countdown {
        font-size: 48px;
        font-weight: bold;
        margin: 20px 0;
        color: #2c3e50;
    }
    
    .redirect-message {
        margin-bottom: 20px;
        color: #555;
    }
    
    .btn-redirect {
        background-color: #3498db;
        color: white;
        border: none;
        padding: 12px 24px;
        font-size: 16px;
        border-radius: 4px;
        cursor: pointer;
        transition: background-color 0.3s ease;
    }
    
    .btn-redirect:hover {
        background-color: #2980b9;
    }
    
    .btn-redirect:focus {
        outline: none;
        box-shadow: 0 0 0 3px rgba(52, 152, 219, 0.3);
    }
</style>

```

