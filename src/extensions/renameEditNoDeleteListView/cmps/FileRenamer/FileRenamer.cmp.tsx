import React, { useState } from 'react';
import styles from './FileRenamer.module.scss';
import { ListViewCommandSetContext } from '@microsoft/sp-listview-extensibility';
import { FileRenamerService } from '../../service/fileRename.service';
import { validateSPFieldMsg } from '../../service/fileRename.service';
import { Modal, Box, Typography, Button, TextField, IconButton, InputAdornment, Stack } from '@mui/material';
import CloseIcon from '@mui/icons-material/Close';
import { toast } from 'react-hot-toast';
import {createTheme, ThemeProvider} from '@mui/material/styles';
import { CacheProvider } from '@emotion/react';
import createCache from '@emotion/cache';
import { prefixer } from 'stylis';
import rtlPlugin from '@mui/stylis-plugin-rtl';

export const cacheRtl = createCache({
    key: 'muirtl',
    stylisPlugins: [prefixer, rtlPlugin],
});

interface FileRenamerProps {
    context: ListViewCommandSetContext;
    selectedItem: any;
    unMountDialog?: () => void;
}
    
export default function FileRenamer({ context, selectedItem, unMountDialog }: FileRenamerProps) {
    const [fileName, setFileName] = useState(selectedItem.getValueByName('FileLeafRef').toString() || '');
    const [isModalOpen, setIsModalOpen] = useState(true);
    const [validationError, setValidationError] = useState<string | null>(null);

    // handling the close for the modal.
    const handleClose = () => {
        setIsModalOpen(false);
        if (unMountDialog) {
            unMountDialog();
        }
    };

    // Handle file name change with real-time validation
    const handleFileNameChange = (newValue: string) => {
        setFileName(newValue);
        // Don't show error if empty (just disable button)
        if (!newValue || newValue.trim() === '') {
            setValidationError(null);
            return;
        }
        // Validate in real-time for non-empty values
        const error = validateSPFieldMsg(newValue);
        setValidationError(error);
    };

    const handleRename = () => {
        // Validate the file name
        const validationError = validateSPFieldMsg(fileName);
        if (validationError) {
            toast.error(validationError);
            return;
        }

        // Call the file renamer service and provide feedback to the user
        FileRenamerService(context, selectedItem, fileName).then(() => {
            toast.success('הקובץ שונה בהצלחה!');
            handleClose();
        }).catch((err: any) => {
            console.log('err for toaster : ', err);
            if(err.status === 400 && err.response.data.includes("already exists")){
                toast.error('שם הקובץ כבר קיים');
                return;
            }
            if(err.status === 400 && err.response.data.includes("locked")){
                toast.error('הקובץ נמצא בשימוש, אין אפשרות לשנות את השם כעת');
                return;
            }
            if(err.status === 408){
                toast.error(err.response.data)
                return;
            }
            toast.error('שגיאה בשינוי שם הקובץ');
        });
    }

    const originalName: string = selectedItem.getValueByName('FileLeafRef').toString();
    const lastDotIndex = originalName.lastIndexOf('.');
    const extension = lastDotIndex !== -1 ? originalName.substring(lastDotIndex) : '';

    const theme = createTheme({
        direction: 'rtl',
        shape: { borderRadius: 2 },
    });

    return (
        <CacheProvider value={cacheRtl}>
        <ThemeProvider theme={theme}>
        <Modal 
            sx={{direction:"rtl !important"}}
            open={isModalOpen}
            onClose={handleClose}
            aria-labelledby="modal-modal-title"
            aria-describedby="modal-modal-description"
        >
            <Box
                className={styles.modal_style}
                sx={(t) => ({
                    bgcolor: 'background.paper',
                    boxShadow: 24,
                    p: 3,
                    width: { xs: '90vw', sm: t.spacing(60) , lg : '400px' },
                    gap: t.spacing(2),
                    borderRadius: t.shape.borderRadius,
                })}
            >
                <Stack direction="row" alignItems="center" justifyContent="space-between" sx={{ mb: 2 }}>
                    <Typography id="modal-modal-title" fontFamily={"Calibri"} fontSize={"1.5rem"} className={styles.modal_title}>
                        שינוי שם
                    </Typography>
                    <IconButton aria-label="close" onClick={handleClose} size="small">
                        <CloseIcon />
                    </IconButton>
                </Stack>
                {/* <div style={{display:"flex"}}> */}

                <Stack direction="row" alignItems="flex-end" spacing={1} sx={{ mb: 2 }}>
                    <TextField
                        value={fileName.lastIndexOf('.') !== -1 ? fileName.substring(0, fileName.lastIndexOf('.')) : fileName}
                        onChange={(e) => handleFileNameChange(e.target.value)}
                        onKeyDown={(e) => {
                            if (e.key === 'Enter' && fileName && fileName.trim() !== '' && !validationError) {
                                handleRename();
                            }
                        }}
                        variant="outlined"
                        error={!!validationError}
                        helperText={validationError || ''}
                        
                        sx={(t) => ({
                            flexGrow: 1,
                            '& .MuiOutlinedInput-input': {
                                paddingTop: t.spacing(0.8),
                                paddingBottom: t.spacing(0.8),
                           
                            },
                            // Outline border colors for hover and focus
                            '& .MuiOutlinedInput-root .MuiOutlinedInput-notchedOutline': {
                                borderColor: "#00787b",
                            },
                            '& .MuiOutlinedInput-root:hover .MuiOutlinedInput-notchedOutline': {
                                borderColor: "#00787b"
                            },
                            '& .MuiOutlinedInput-root.Mui-focused .MuiOutlinedInput-notchedOutline': {
                                borderColor: "#00787b"
                            },
                        })}
                         
                    />
                    {extension && (
                        <Typography variant="body2" color="text.secondary">.{extension.replace(/^\./, '')}</Typography>
                    )}
                </Stack>
                {/* </div> */}
                <Stack direction="row" justifyContent="flex-end" spacing={2} sx={{mt:2}}>
                
                    <Button
                        style={{backgroundColor:'#00787b', color:'white'}}
                        variant='contained'
                        onClick={handleRename}
                        disabled={!fileName || fileName.trim() === '' || !!validationError}
                        sx={{ fontFamily: 'Calibri' }}
                    >
                        שמור
                    </Button>
                </Stack>
            </Box>
        </Modal>
        </ThemeProvider>
        </CacheProvider>
    );
}